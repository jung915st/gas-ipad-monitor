// Config.gs — 版本、試算表分頁、設定讀取、初始化與選單

const APP_VERSION = '1.6.0';

const SHEET_SETTINGS = '設定';
const SHEET_CARTS = '充電車';
const SHEET_STATUS = '平板狀態';
const SHEET_LOG = '接收紀錄';
const SHEET_REFS = '位置參考點';
const CART_HOME_HEADER = '預定位置（教室）';
const REF_HEADERS = ['位置', '緯度', '經度', '來源', '更新時間'];
const SHEET_APS = 'AP 對照';
const SHEET_WIFI = 'Wi-Fi 連線';
const AP_HEADERS = ['AP 名稱', '註釋（AirWave）', '教室'];
const WIFI_HEADERS = ['平板', 'Wi-Fi MAC', 'AP', '教室', '關聯時間'];
const SHEET_SNAP = '位置紀錄';
const SNAP_HEADERS = ['日期', '時間', '充電車', '預定位置', '位置', '來源', '狀態', '不在車上(台)', '不在車上的平板（名稱@位置）'];
const SNAP_KEEP_DAYS = 90;
const LOG_MAX_ROWS = 500;
const IMPORT_FOLDER_NAME = 'iPad 電量匯入（SudoMDM Excel）';
const IMPORTED_SUBFOLDER = '已匯入';

// [鍵, 預設值, 說明]
const SETTING_DEFS = [
  ['學校名稱', '', '顯示在儀表板標題下方'],
  ['通知信箱', '', '收到通知的 Email，多個用逗號分隔（例如網域管理者帳號）'],
  ['通知時段', '07:00-17:00', '電量問題只在這段時間寄信；登入過期通知不受限'],
  ['危險門檻(%)', 20, '低於此電量為「危險」'],
  ['偏低門檻(%)', 50, '低於此電量為「偏低」'],
  ['半夜門檻(%)', 80, '學生機半夜回報低於此電量，且之後沒回升 → 待查'],
  ['半夜時段', '00:00-07:30', '判斷「半夜沒充飽」的時段'],
  ['連續低電量間隔(小時)', 2, '最新回報與至少這麼久之前的回報都偏低且沒回升 → 待查'],
  ['久未回報(小時)', 72, '超過這麼久沒跟 MDM 聯絡 → 久未回報'],
  ['收集器停止通知(分鐘)', 60, '超過這麼久沒收到收集器資料就寄信，請人重新登入 SudoMDM'],
  ['改用手動匯出(小時)', 24, '停止通知寄出後超過這麼久仍沒資料，寄信請改用手動匯出 Excel'],
  ['排除標籤', '故障移出,待報廢', '有這些標籤的平板不列入巡檢，逗號分隔'],
  ['匯入資料夾ID', '', '初始化時自動建立；把 SudoMDM 匯出的 Excel 放進這個資料夾'],
  ['收集密鑰', '', '初始化時自動產生；填到 Tampermonkey 收集腳本'],
  ['離車判定距離(公尺)', 30, '平板離所屬充電車中心超過這個距離，列為「不在車上」（MDM 定位誤差約 10～30 公尺）'],
  ['位置判定距離(公尺)', 25, '充電車中心離「預定位置」的參考點在這個距離內，算「在預定位置」'],
  ['位置紀錄時間', '07:30', '每天這個時間後自動記錄一次各車位置（Wi-Fi 優先，沒有新的 Wi-Fi 資料就用經緯度），儀表板列出跟前一次比的變動'],
  ['網頁網址', '', '儀表板正式部署網址（結尾 /exec，例如 https://script.google.com/a/macros/學校網域/s/部署ID/exec）；收集腳本與通知信都用這個網址'],
];

// [標籤, 顯示名稱, 類型, 排序]
const DEFAULT_CARTS = [
  ['A車', 'A車', '學生', 1], ['B車', 'B車', '學生', 2], ['C車', 'C車', '學生', 3], ['D車', 'D車', '學生', 4],
  ['E車', 'E車', '學生', 5], ['F車', 'F車', '學生', 6], ['G車', 'G車', '學生', 7], ['H車', 'H車', '學生', 8],
  ['國際教室', '國際教室', '學生', 9], ['ipad 6th', 'iPad 6th', '學生', 10], ['白車', '白車', '學生', 11],
];

const STATUS_HEADERS = ['名稱', '充電車', '編號', '類型', '電量(%)', '回報時間', 'iOS', '型號', '標籤',
  '狀態', '原因', '已檢查', '資料來源', '收到時間', '資料（程式用，請勿編輯）'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { return ss_().getSheetByName(name); }

function readSettings_() {
  const out = {};
  SETTING_DEFS.forEach(d => { out[d[0]] = d[1]; });
  const sh = sheet_(SHEET_SETTINGS);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      const k = String(r[0]).trim();
      if (k) out[k] = typeof r[1] === 'string' ? r[1].trim() : r[1];
    });
  }
  return out;
}

function setSetting_(key, value) {
  const sh = sheet_(SHEET_SETTINGS);
  const n = sh.getLastRow();
  const keys = n >= 2 ? sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 2, 2).setValue(value);
  else sh.appendRow([key, value, '']);
}

function num_(v, d) { const n = Number(v); return isFinite(n) && String(v) !== '' ? n : d; }
function splitList_(v) { return String(v || '').split(/[,，、\n]/).map(s => s.trim()).filter(Boolean); }
function range_(v, d) {
  const m = String(v || '').match(/^\s*(\d{1,2}:\d{2})\s*[-~～]\s*(\d{1,2}:\d{2})\s*$/);
  return m ? [m[1].padStart(5, '0'), m[2].padStart(5, '0')] : d;
}

function rulesFromSettings_(cfg) {
  const night = range_(cfg['半夜時段'], ['00:00', '07:30']);
  return {
    dangerBelow: num_(cfg['危險門檻(%)'], 20),
    lowBelow: num_(cfg['偏低門檻(%)'], 50),
    nightBelow: num_(cfg['半夜門檻(%)'], 80),
    nightStart: night[0], nightEnd: night[1],
    consecHours: num_(cfg['連續低電量間隔(小時)'], 2),
    staleHours: num_(cfg['久未回報(小時)'], 72),
  };
}

function readCarts_() {
  const sh = sheet_(SHEET_CARTS);
  if (!sh || sh.getLastRow() < 2) return DEFAULT_CARTS.map(cartRow_);
  return sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(5, sh.getMaxColumns())).getValues()
    .filter(r => String(r[0]).trim())
    .map(cartRow_);
}
function cartRow_(r) {
  return { label: String(r[0]).trim(), name: String(r[1] || r[0]).trim(), kind: String(r[2]).indexOf('教師') >= 0 ? 'teacher' : 'student', order: num_(r[3], 99),
    home: String(r[4] === undefined ? '' : r[4]).trim() };
}

// 位置參考點：[{ name, g:[lat,lng], source, at }]
function readRefs_() {
  const sh = sheet_(SHEET_REFS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .map(r => ({ name: String(r[0]).trim(), g: parseLatLng(r[1], r[2]), source: String(r[3]), at: r[4] }))
    .filter(r => r.name && r.g);
}

// AP 對照：{ AP名稱: 教室 }
function readApRooms_() {
  const sh = sheet_(SHEET_APS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
    const ap = String(r[0]).trim();
    if (ap) out[ap] = String(r[2]).trim() || roomFromNote(r[1]);
  });
  return out;
}

// Wi-Fi 連線：{ mac: { ap, t } }
function readWifi_() {
  const sh = sheet_(SHEET_WIFI);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(r => {
    const mac = normMac(r[1]);
    if (mac) out[mac] = { ap: String(r[2]).trim(), t: toMs(r[4]) };
  });
  return out;
}

function replaceSheet_(name, headers, rows) {
  let sh = sheet_(name);
  if (!sh) {
    try { sh = ss_().insertSheet(name); sh.setFrozenRows(1); } catch (e) { sh = sheet_(name); if (!sh) throw e; } // 同時建立時改用已存在的
  }
  const old = sh.getLastRow();
  if (old > 0) sh.getRange(1, 1, old, headers.length).clearContent();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  if (rows.length) {
    const rg = sh.getRange(2, 1, rows.length, headers.length);
    rg.setNumberFormat('@');
    rg.setValues(rows);
  }
  return sh;
}

function geoFromSettings_(cfg) {
  return { awayM: num_(cfg['離車判定距離(公尺)'], DEFAULT_GEO.awayM), homeM: num_(cfg['位置判定距離(公尺)'], DEFAULT_GEO.homeM), minDevices: DEFAULT_GEO.minDevices };
}

// 充電車第 5 欄「預定位置」與「位置參考點」分頁（舊試算表沒有的話補上）
function ensureGeoSheets_() {
  const c = sheet_(SHEET_CARTS);
  if (c && String(c.getRange(1, 5).getValue()).trim() === '') {
    c.getRange(1, 5).setValue(CART_HOME_HEADER).setFontWeight('bold');
    c.setColumnWidth(5, 160);
  }
  if (!sheet_(SHEET_REFS)) {
    const r = ss_().insertSheet(SHEET_REFS);
    r.getRange(1, 1, 1, REF_HEADERS.length).setValues([REF_HEADERS]).setFontWeight('bold');
    r.setFrozenRows(1);
    r.getRange(1, 6).setValue('說明：「位置」要跟充電車的預定位置寫法一樣（例如 C204）。可用選單「以目前位置校正預定位置」自動填，也可自己從 Google 地圖查經緯度填入。');
  }
}

// ---------- 選單與初始化 ----------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('iPad 電量')
    .addItem('初始化／修復設定', 'menuSetup')
    .addItem('顯示收集器設定（網址與密鑰）', 'menuCollectorInfo')
    .addSeparator()
    .addItem('立即檢查匯入資料夾', 'menuImportNow')
    .addItem('重新計算狀態', 'menuRecompute')
    .addItem('以目前位置校正預定位置（車都在定位時執行）', 'menuCalibrate')
    .addItem('立即記錄今天的位置', 'menuSnapshot')
    .addItem('寄送測試信', 'menuTestMail')
    .addSeparator()
    .addItem('關於', 'menuAbout')
    .addToUi();
}

function setup_() {
  const ss = ss_();
  let sh = sheet_(SHEET_SETTINGS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_SETTINGS);
    sh.getRange(1, 1, 1, 3).setValues([['設定', '值', '說明']]).setFontWeight('bold');
    sh.getRange(2, 1, SETTING_DEFS.length, 3).setValues(SETTING_DEFS);
    sh.setColumnWidth(1, 180); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 460);
    sh.setFrozenRows(1);
  } else {
    const have = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
    SETTING_DEFS.forEach(d => { if (have.indexOf(d[0]) < 0) sh.appendRow(d); });
  }
  if (!sheet_(SHEET_CARTS)) {
    const c = ss.insertSheet(SHEET_CARTS);
    c.getRange(1, 1, 1, 4).setValues([['標籤（SudoMDM 載具標籤）', '顯示名稱', '類型（學生／教師）', '排序']]).setFontWeight('bold');
    c.getRange(2, 1, DEFAULT_CARTS.length, 4).setValues(DEFAULT_CARTS);
    c.setColumnWidth(1, 220); c.setFrozenRows(1);
  }
  ensureGeoSheets_();
  if (!sheet_(SHEET_STATUS)) {
    const s = ss.insertSheet(SHEET_STATUS);
    s.getRange(1, 1, 1, STATUS_HEADERS.length).setValues([STATUS_HEADERS]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange(1, 1, s.getMaxRows(), STATUS_HEADERS.length).setNumberFormat('@');
  }
  if (!sheet_(SHEET_LOG)) {
    const l = ss.insertSheet(SHEET_LOG);
    l.getRange(1, 1, 1, 5).setValues([['時間', '來源', '台數', '結果', '說明']]).setFontWeight('bold');
    l.setFrozenRows(1);
  }
  const first = ss.getSheets()[0];
  if (first.getName() !== SHEET_SETTINGS && first.getLastRow() === 0 && ss.getSheets().length > 4) ss.deleteSheet(first);

  const cfg = readSettings_();
  if (!cfg['收集密鑰']) setSetting_('收集密鑰', Utilities.getUuid().replace(/-/g, ''));
  let folderId = cfg['匯入資料夾ID'];
  let folder = null;
  try { if (folderId) folder = DriveApp.getFolderById(folderId); } catch (e) { folder = null; }
  if (!folder) {
    folder = DriveApp.createFolder(IMPORT_FOLDER_NAME);
    setSetting_('匯入資料夾ID', folder.getId());
  }
  const subs = folder.getFoldersByName(IMPORTED_SUBFOLDER);
  if (!subs.hasNext()) folder.createFolder(IMPORTED_SUBFOLDER);

  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(15).create();
  return folder;
}

function menuSetup() {
  const folder = setup_();
  SpreadsheetApp.getUi().alert('初始化完成',
    '已建立分頁、收集密鑰、每 15 分鐘的檢查排程，以及匯入資料夾：\n' + folder.getUrl() +
    '\n\n下一步：\n1. 在「設定」填學校名稱與通知信箱\n2. 選單「顯示收集器設定」取得網址與密鑰，填到 Tampermonkey 收集腳本',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

// The web app URL. ScriptApp.getService().getUrl() can point at a URL that does not open
// (seen with clasp deployments), so the 網頁網址 setting wins when it is filled in.
function webUrl_() {
  return String(readSettings_()['網頁網址'] || '').trim() || ScriptApp.getService().getUrl() || '';
}

function menuCollectorInfo() {
  const cfg = readSettings_();
  const url = webUrl_() || '（尚未部署網頁應用程式）';
  SpreadsheetApp.getUi().alert('收集器設定',
    '在 Tampermonkey 選單「設定 GAS 網址與密鑰」填入：\n\n網址：\n' + url + '\n\n密鑰：\n' + (cfg['收集密鑰'] || '（請先執行初始化）') +
    '\n\n網址必須是正式部署（結尾 /exec）的網址；請先在「設定」的「網頁網址」填入部署網址。',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuImportNow() {
  const res = importFromFolder_();
  SpreadsheetApp.getUi().alert('匯入結果', res.length ? res.join('\n') : '資料夾裡沒有新的 Excel 檔。', SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuRecompute() {
  recompute_();
  SpreadsheetApp.getUi().alert('已依最新設定重新計算全部平板狀態。');
}

function menuCalibrate() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('以目前位置校正預定位置',
    '會把每台車「目前推算的中心座標」存成它「預定位置」的參考點。\n請確定各車現在都停在預定位置，再按「確定」。', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  const r = calibrateHomes_();
  ui.alert('已校正 ' + r.done.length + ' 台車' + (r.done.length ? '：' + r.done.join('、') : '') +
    (r.skipped.length ? '\n\n沒校正：' + r.skipped.join('、') : ''));
}

function menuSnapshot() {
  const r = takeSnapshot_(Date.now());
  SpreadsheetApp.getUi().alert('已記錄 ' + r.date + ' 的位置（' + r.count + ' 台車）。\n變動：車 ' + r.diff.carts.length + ' 台、平板 ' + r.diff.devices.length + ' 台。');
}

function menuTestMail() {
  const cfg = readSettings_();
  const to = splitList_(cfg['通知信箱']).join(',');
  if (!to) { SpreadsheetApp.getUi().alert('請先在「設定」填通知信箱。'); return; }
  MailApp.sendEmail({ to: to, subject: '[iPad 電量] 測試信', body: '這是 iPad 電量監控站的測試信。\n儀表板：' + webUrl_() });
  SpreadsheetApp.getUi().alert('已寄出測試信到 ' + to);
}

function menuAbout() {
  const p = PropertiesService.getScriptProperties().getProperties();
  SpreadsheetApp.getUi().alert('iPad 電量監控站 v' + APP_VERSION,
    '最後收到資料：' + (p.LAST_INGEST_AT ? fmtTime(+p.LAST_INGEST_AT) + '（' + (p.LAST_SOURCE || '') + '）' : '尚無') +
    '\n收集器最後送出：' + (p.LAST_COLLECTOR_AT ? fmtTime(+p.LAST_COLLECTOR_AT) : '尚無') +
    '\n健康狀態：' + (p.HEALTH_STATE || 'ok'),
    SpreadsheetApp.getUi().ButtonSet.OK);
}
