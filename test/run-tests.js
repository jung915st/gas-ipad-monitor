// Node 測試：載入全部 .gs，用記憶體中的假 Apps Script 服務，測試判斷規則、分組、Excel 解析、
// 收集器送資料、通知與過期備案流程。
//   node test/run-tests.js [project-dir]
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const dir = process.argv[2] || path.join(__dirname, '..');
const H = 3600 * 1000;
const T = s => Date.parse(s.replace(' ', 'T') + '+08:00'); // 臺北時間字串 → ms

// ---------- 假服務 ----------
const mails = [];
let clock = T('2026-12-05 08:00');

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr: nr || 1, nc: nc || 1 }); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(this.sh.get(this.r + i, this.c + j)); out.push(row); }
    return out;
  }
  setValues(v) {
    assert.strictEqual(v.length, this.nr, 'rows'); v.forEach((row, i) => { assert.strictEqual(row.length, this.nc, 'cols'); row.forEach((x, j) => this.sh.set(this.r + i, this.c + j, x)); });
    return this;
  }
  setValue(v) { this.sh.set(this.r, this.c, v); return this; }
  getValue() { return this.sh.get(this.r, this.c); }
  clearContent() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.set(this.r + i, this.c + j, ''); return this; }
  setNumberFormat() { return this; }
  setFontWeight() { return this; }
}
class Sheet {
  constructor(name) { this.name = name; this.cells = []; }
  get(r, c) { const row = this.cells[r - 1]; const v = row ? row[c - 1] : undefined; return v === undefined ? '' : v; }
  set(r, c, v) { while (this.cells.length < r) this.cells.push([]); this.cells[r - 1][c - 1] = v; }
  getRange(r, c, nr, nc) { return new Range(this, r, c, nr, nc); }
  getLastRow() { for (let i = this.cells.length; i > 0; i--) if ((this.cells[i - 1] || []).some(v => v !== '' && v !== undefined)) return i; return 0; }
  getMaxRows() { return 1000; }
  getName() { return this.name; }
  appendRow(row) { const r = this.getLastRow() + 1; row.forEach((v, j) => this.set(r, j + 1, v)); }
  insertRowAfter(r) { this.cells.splice(r, 0, []); }
  deleteRows(r, n) { this.cells.splice(r - 1, n); }
  setFrozenRows() {} setColumnWidth() {}
  getMaxColumns() { return 26; }
}
const sheets = {};
const ss = {
  getSheetByName: n => sheets[n] || null,
  insertSheet: n => (sheets[n] = new Sheet(n)),
  getSheets: () => Object.values(sheets),
  deleteSheet: s => { delete sheets[s.name]; },
};
// 假雲端硬碟：一個匯入資料夾（含「已匯入」子資料夾）
const drive = { files: [], done: [] };
let fileSeq = 0;
function driveFolder(id) {
  return {
    getUrl: () => 'https://drive.google.com/drive/folders/' + id,
    getFoldersByName: () => { let used = false; return { hasNext: () => !used, next: () => { used = true; return { createFolder() {} , _done: true }; } }; },
    createFolder: () => ({}),
    createFile: blob => { const f = { name: blob.name, blob, created: ++fileSeq,
      getName() { return this.name; }, getMimeType: () => blob.type, getBlob: () => blob, getDateCreated() { return this.created; },
      setName(n) { this.name = n; }, setTrashed() { drive.files = drive.files.filter(x => x !== this); },
      moveTo() { drive.files = drive.files.filter(x => x !== this); drive.done.push(this); } }; drive.files.push(f); return f; },
    getFiles: () => { const list = drive.files.slice(); let i = 0; return { hasNext: () => i < list.length, next: () => list[i++] }; },
  };
}
function parseCsv(t) {
  return t.trim().split(/\r?\n/).map(l => { const o = []; let cur = '', q = false;
    for (const ch of l) { if (ch === '"') { q = !q; continue; } if (ch === ',' && !q) { o.push(cur); cur = ''; continue; } cur += ch; }
    o.push(cur); return o; });
}
const props = {};
const ctx = {
  console, JSON, Math, Date: class extends Date { constructor(...a) { if (a.length) super(...a); else super(clock); } static now() { return clock; } },
  SpreadsheetApp: { getActiveSpreadsheet: () => ss },
  PropertiesService: { getScriptProperties: () => ({
    getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = String(v); },
    setProperties: o => Object.keys(o).forEach(k => { props[k] = String(o[k]); }), deleteProperty: k => { delete props[k]; },
    getProperties: () => Object.assign({}, props),
  }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }), getDocumentLock: () => ({ tryLock() { return true; }, releaseLock() {} }) },
  MailApp: { sendEmail: m => mails.push(m) },
  ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/a/macros/example.edu.tw/s/TEST/exec' }) },
  DriveApp: { getFolderById: id => driveFolder(id) },
  MimeType: { GOOGLE_SHEETS: 'sheet', CSV: 'text/csv', MICROSOFT_EXCEL: 'xlsx', MICROSOFT_EXCEL_LEGACY: 'xls' },
  ContentService: { createTextOutput: s => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
  Utilities: { getUuid: () => '00000000-0000-0000-0000-000000000000', parseCsv: t => parseCsv(t),
    newBlob: (text, type, name) => ({ text, type, name, getDataAsString: () => text }) },
};
ctx.module = undefined;
vm.createContext(ctx);
const files = fs.readdirSync(dir).filter(f => f.endsWith('.gs')).sort((a, b) => (a === 'Rules.gs' ? -1 : b === 'Rules.gs' ? 1 : a.localeCompare(b)));
// const/let 在 vm 的 script 之間不共用，所以合成一份再執行（與 Apps Script 共用全域的行為相同）
const src = files.map(f => fs.readFileSync(path.join(dir, f), 'utf8')).join('\n;\n') +
  '\n;this.__x = { DEFAULT_RULES, toMs, fmtTime, inWindow, parseBattery, addPoint, evaluate, assignCart, mergeDevices, parseExportRows,' +
  ' readSettings_, setSetting_, ingest_, readRecords_, dashboardData_, setChecked_, doPost, checkHealth_, notifyProblems_, recompute_,' +
  ' setCartHome_, calibrateHomes_, importAirwave_, uploadAirwave_, takeSnapshot_, maybeSnapshot_, cartSnapshot, diffSnapshots, SHEET_SNAP, readWifi_, readApRooms_, parseAirwave, cartWifi, roomCode, SHEET_WIFI, SHEET_APS, readRefs_, distM, cartPosition, locateCart, parseLatLng, SHEET_REFS,' +
  ' SETTING_DEFS, DEFAULT_CARTS, STATUS_HEADERS, SHEET_SETTINGS, SHEET_CARTS, SHEET_STATUS, SHEET_LOG };';
vm.runInContext(src, ctx, { filename: 'all.gs' });
const G = ctx.__x;

let passed = 0;
const same = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), JSON.parse(JSON.stringify(b)));
function test(name, fn) {
  try { fn(); passed++; console.log('ok  ' + name); }
  catch (e) { console.error('FAIL ' + name + '\n  ' + (e.stack || e)); process.exitCode = 1; }
}

// ---------- 規則 ----------
test('toMs / fmtTime 以臺北時間換算', () => {
  assert.strictEqual(G.toMs('2026-12-05 07:02:50'), Date.parse('2026-12-04T23:02:50Z'));
  assert.strictEqual(G.fmtTime(G.toMs('2026-12-05 07:02:50')), '2026-12-05 07:02:50');
  assert.strictEqual(G.toMs('2026/12/5 7:02'), Date.parse('2026-12-04T23:02:00Z'));
  assert.strictEqual(G.toMs(''), null);
  assert.strictEqual(G.toMs('不是時間'), null);
});

test('parseBattery 支援 0–1 小數、百分比字串', () => {
  assert.strictEqual(G.parseBattery('1'), 100);
  assert.strictEqual(G.parseBattery('0.02'), 2);
  assert.strictEqual(G.parseBattery(0.545), 55);
  assert.strictEqual(G.parseBattery('54%'), 54);
  assert.strictEqual(G.parseBattery(87), 87);
  assert.strictEqual(G.parseBattery(''), null);
  assert.strictEqual(G.parseBattery('abc'), null);
});

test('inWindow 判斷半夜時段（含跨午夜）', () => {
  assert.ok(G.inWindow(T('2026-12-05 03:00'), '00:00', '07:30'));
  assert.ok(!G.inWindow(T('2026-12-05 07:30'), '00:00', '07:30'));
  assert.ok(G.inWindow(T('2026-12-05 23:00'), '22:00', '06:00'));
  assert.ok(!G.inWindow(T('2026-12-05 12:00'), '22:00', '06:00'));
});

test('addPoint 不重複、依天數與筆數裁切', () => {
  const now = T('2026-12-20 08:00');
  let h = [[T('2026-12-01 08:00'), 50]];
  h = G.addPoint(h, T('2026-12-19 08:00'), 60, now);
  same(h, [[T('2026-12-19 08:00'), 60]]); // 14 天前的被移除
  h = G.addPoint(h, T('2026-12-19 08:00'), 61, now);
  assert.strictEqual(h.length, 1);
  assert.strictEqual(h[0][1], 61);
  h = G.addPoint(h, T('2026-12-18 08:00'), 10, now); // 較舊的不加入
  assert.strictEqual(h.length, 1);
  let many = [];
  for (let i = 0; i < 100; i++) many = G.addPoint(many, now - (100 - i) * 60000, 50, now);
  assert.strictEqual(many.length, 80);
});

function rec(o) { return Object.assign({ kind: 'student', history: [] }, o); }

test('evaluate：正常、偏低、危險', () => {
  const now = T('2026-12-05 10:00'), t = T('2026-12-05 09:50');
  assert.strictEqual(G.evaluate(rec({ bat: 90, t, history: [[t, 90]] }), now).status, 'ok');
  assert.strictEqual(G.evaluate(rec({ bat: 35, t, history: [[t, 35]] }), now).status, 'low');
  assert.strictEqual(G.evaluate(rec({ bat: 12, t, history: [[t, 12]] }), now).status, 'danger');
  assert.strictEqual(G.evaluate(rec({ bat: 20, t, history: [[t, 20]] }), now).status, 'low');
});

test('evaluate：久未回報優先於電量', () => {
  const now = T('2026-12-05 10:00');
  const ev = G.evaluate(rec({ bat: 5, t: T('2026-12-02 03:18') }), now);
  assert.strictEqual(ev.status, 'stale');
  assert.ok(!ev.flags.danger);
  assert.strictEqual(G.evaluate(rec({ bat: null, t: null }), now).status, 'stale');
});

test('evaluate：半夜沒充飽 → 待查；回升 2% 以上解除；老師機不判斷', () => {
  const now = T('2026-12-05 08:00');
  const h = [[T('2026-12-05 02:00'), 70], [T('2026-12-05 06:00'), 69]];
  const ev = G.evaluate(rec({ bat: 69, t: T('2026-12-05 06:00'), history: h }), now);
  assert.strictEqual(ev.status, 'check');
  assert.ok(ev.flags.night);
  const h2 = h.concat([[T('2026-12-05 07:50'), 72]]);
  assert.ok(!G.evaluate(rec({ bat: 72, t: T('2026-12-05 07:50'), history: h2 }), now).flags.night);
  assert.ok(!G.evaluate(rec({ kind: 'teacher', bat: 69, t: T('2026-12-05 06:00'), history: h }), now).flags.night);
  // 半夜電量 85% 不算
  const ok = [[T('2026-12-05 02:00'), 85]];
  assert.strictEqual(G.evaluate(rec({ bat: 85, t: T('2026-12-05 02:00'), history: ok }), now).status, 'ok');
  // 超過 24 小時前的半夜不算
  const old = [[T('2026-12-04 02:00'), 60], [T('2026-12-05 09:00'), 60]];
  assert.ok(!G.evaluate(rec({ bat: 60, t: T('2026-12-05 09:00'), history: old }), T('2026-12-05 09:10')).flags.night);
});

test('evaluate：連續低電量（2 小時以上都低於 50% 且沒回升）', () => {
  const now = T('2026-12-05 13:00');
  const h = [[T('2026-12-05 10:00'), 45], [T('2026-12-05 11:30'), 44], [T('2026-12-05 12:30'), 40]];
  const ev = G.evaluate(rec({ bat: 40, t: T('2026-12-05 12:30'), history: h }), now);
  assert.ok(ev.flags.consec);
  assert.strictEqual(ev.status, 'check');
  const up = [[T('2026-12-05 10:00'), 30], [T('2026-12-05 12:30'), 40]];
  assert.ok(!G.evaluate(rec({ bat: 40, t: T('2026-12-05 12:30'), history: up }), now).flags.consec);
  const short = [[T('2026-12-05 11:00'), 45], [T('2026-12-05 12:30'), 40]];
  assert.ok(!G.evaluate(rec({ bat: 40, t: T('2026-12-05 12:30'), history: short }), now).flags.consec);
});

const CARTS = [['A車', 'A車', '學生', 1], ['C車', 'C車', '學生', 3], ['國際教室', '國際教室', '學生', 9], ['ipad 6th', 'iPad 6th', '學生', 10], ['白車', '白車', '學生', 11]]
  .map(r => ({ label: r[0], name: r[1], kind: 'student', order: r[3] }));
const EX = ['故障移出', '待報廢'];

test('assignCart：依標籤分車、命名規則取編號、老師機與排除標籤', () => {
  same(G.assignCart({ name: 'C01S-lres-111eLearning', labels: ['學生機', 'C車', '教育部MDM'] }, CARTS, EX),
    { cart: 'C車', kind: 'student', slot: '1', excluded: false });
  same(G.assignCart({ name: 'Atea-lres-111eLearning', labels: ['A車', '教師機'], teacher: true }, CARTS, EX),
    { cart: 'A車', kind: 'teacher', slot: '師', excluded: false });
  same(G.assignCart({ name: '113-iPAD10-國際教室005', labels: ['學生機', '國際教室'] }, CARTS, EX),
    { cart: '國際教室', kind: 'student', slot: '5', excluded: false });
  same(G.assignCart({ name: 'S54', labels: ['ipad 6th ', '學生機', '待報廢'] }, CARTS, EX),
    { cart: 'iPad 6th', kind: 'student', slot: '54', excluded: true });
  // 沒有車標籤 → 依名稱字首
  assert.strictEqual(G.assignCart({ name: 'A07S-lres-111eLearning', labels: ['學生機'] }, CARTS, EX).cart, 'A車');
  assert.strictEqual(G.assignCart({ name: 'Z99', labels: [] }, CARTS, EX).cart, '未分車');
});

test('mergeDevices：新回報加入歷史、舊資料不覆蓋、完整清單移除消失的平板、新回報取消勾選', () => {
  const opts = (now, full) => ({ source: 'collector', now, full, carts: CARTS, exclude: EX });
  let recs = G.mergeDevices([], [
    { name: 'C01S-lres-111eLearning', labels: ['C車'], bat: '0.8', last: '2026-12-05 07:00:00' },
    { name: 'C02S-lres-111eLearning', labels: ['C車'], bat: '1', last: '2026-12-05 07:00:00' },
  ], opts(T('2026-12-05 08:00'), true));
  assert.strictEqual(recs.length, 2);
  assert.strictEqual(recs[0].bat, 80);
  recs[0].checkedAt = T('2026-12-05 08:10');
  // 同一時間的回報：不加歷史、勾選保留
  recs = G.mergeDevices(recs, [{ name: 'C01S-lres-111eLearning', labels: ['C車'], bat: '0.8', last: '2026-12-05 07:00:00' }], opts(T('2026-12-05 08:15'), false));
  assert.strictEqual(recs.length, 2);
  assert.strictEqual(recs.find(r => r.name.startsWith('C01')).history.length, 1);
  assert.ok(recs.find(r => r.name.startsWith('C01')).checkedAt);
  // 較舊的 Excel 不覆蓋
  recs = G.mergeDevices(recs, [{ name: 'C01S-lres-111eLearning', labels: ['C車'], bat: '10%', last: '2026-12-04 07:00:00' }], Object.assign(opts(T('2026-12-05 08:20'), false), { source: 'excel' }));
  assert.strictEqual(recs.find(r => r.name.startsWith('C01')).bat, 80);
  assert.strictEqual(recs.find(r => r.name.startsWith('C01')).source, 'collector');
  // 新回報 → 歷史 +1、勾選取消；完整清單沒有 C02 → 移除
  recs = G.mergeDevices(recs, [{ name: 'C01S-lres-111eLearning', labels: ['C車'], bat: '0.5', last: '2026-12-05 08:30:00' }], opts(T('2026-12-05 08:35'), true));
  assert.strictEqual(recs.length, 1);
  assert.strictEqual(recs[0].history.length, 2);
  assert.strictEqual(recs[0].checkedAt, null);
});

test('parseExportRows：找表頭、百分比電量、從標籤文字比對已知標籤', () => {
  const values = [
    ['載具管理'],
    ['標籤', '載具名稱', '產品名稱', '操作系統', '電池', '儲存空間', '最後上線時間', '最後狀態'],
    ['DEP 學生機 C車 教育部MDM', 'C01S-lres-111eLearning', 'iPad 10.2"', '27.2', '100%', '67%', '2026-12-05 07:02:50', ''],
    ['ipad 6th 學生機 待報廢', 'S54', 'iPad 6th Gen', '17.7.10', '47%', '', new Date(T('2026-12-04 10:18')), ''],
    ['', '', '', '', '', '', '', ''],
  ];
  const r = G.parseExportRows(values, ['C車', 'ipad 6th', '待報廢', '學生機']);
  assert.strictEqual(r.error, '');
  assert.strictEqual(r.devices.length, 2);
  same(Array.from(r.devices[0].labels).sort(), ['C車', '學生機']);
  assert.strictEqual(G.parseBattery(r.devices[1].bat), 47);
  assert.ok(G.parseExportRows([['名稱', '電池']], []).error);
  assert.ok(G.parseExportRows([['載具名稱', '產品名稱']], []).error.indexOf('電池') >= 0);
});


// ---------- 充電車位置 ----------
const BASE = [24.15, 120.68];
const at = (dn, de) => [BASE[0] + dn / 111195, BASE[1] + de / (111195 * Math.cos(BASE[0] * Math.PI / 180))]; // 往北 dn、往東 de 公尺

test('位置：經緯度解析與距離', () => {
  same(G.parseLatLng('24.1500001', '120.68'), [24.15, 120.68]);
  assert.strictEqual(G.parseLatLng('', '120.6'), null);
  assert.strictEqual(G.parseLatLng(0, 0), null);
  assert.strictEqual(G.parseLatLng('abc', 1), null);
  assert.ok(Math.abs(G.distM(at(0, 0), at(30, 40)) - 50) < 0.5);
});

test('位置：車中心用中位數，離群的平板列為不在車上', () => {
  const ds = [[0, 0], [2, 1], [-1, 2], [1, -2], [-2, -1], [60, 0]].map((p, i) => ({ name: 'B0' + (i + 1), g: at(p[0], p[1]).concat([1000 + i]) }));
  const p = G.cartPosition(ds.concat([{ name: 'B09', g: null }]), { awayM: 30 });
  assert.strictEqual(p.n, 6);
  assert.strictEqual(p.inliers, 5);
  assert.ok(G.distM(p.center, BASE) < 2);
  assert.strictEqual(p.away.length, 1);
  assert.strictEqual(p.away[0].name, 'B06');
  assert.ok(p.away[0].m >= 58 && p.away[0].m <= 62);
  assert.strictEqual(p.movedAt, 1004);
  assert.strictEqual(G.cartPosition(ds.slice(0, 2)).center, null);
});

test('位置：跟預定位置、參考點比較', () => {
  const pos = { center: at(0, 0) };
  const refs = [{ name: 'C204', g: at(5, 0) }, { name: 'D101', g: at(-80, 0) }];
  assert.strictEqual(G.locateCart(pos, 'C204', refs, { homeM: 25 }).status, 'home');
  const away = G.locateCart(pos, 'D101', refs, { homeM: 25 });
  assert.strictEqual(away.status, 'away');
  assert.strictEqual(away.homeM, 80);
  assert.strictEqual(away.nearest, 'C204');
  assert.strictEqual(G.locateCart(pos, 'A301', refs).status, 'noref');
  assert.strictEqual(G.locateCart(pos, '', refs).status, 'nohome');
  assert.strictEqual(G.locateCart({ center: null }, 'C204', refs).status, 'unknown');
});

test('AirWave：辨識用戶端清單與 AP 清單、時間與教室代號', () => {
  const cl = G.parseAirwave([['使用者名稱', '角色', 'MAC 地址', '關聯時間', '裝置'],
    ['x', 'authenticated', '9C:3E:53:C7:5E:0B', '12/19/26, 10:27 AM', 'LRES-AP505-022'],
    ['y', 'denyall', '', '12/19/26, 1:05 PM', 'LRES-AP505-004']]);
  assert.strictEqual(cl.kind, 'clients');
  assert.strictEqual(cl.clients.length, 1);
  same(cl.clients[0], { mac: '9c3e53c75e0b', ap: 'LRES-AP505-022', t: T('2026-12-19 10:27') });
  const aps = G.parseAirwave([['\ufeff裝置', '狀態', '註釋', '用戶端'], ['LRES-AP505-T11', 'Up', '達人樓-南-D321電腦教室', '3']]);
  assert.strictEqual(aps.kind, 'aps');
  same(aps.aps[0], { ap: 'LRES-AP505-T11', note: '達人樓-南-D321電腦教室', room: 'D321電腦教室' });
  assert.strictEqual(G.parseAirwave([['載具名稱', '電池']]), null);
  assert.strictEqual(G.roomCode('d321電腦教室'), 'D321');
});

test('AirWave：同車多數決，舊連線不算，跟預定位置比對', () => {
  const ap = { AP1: '勤學樓-東-C204'.split('-').pop(), AP2: 'A212' };
  const now = T('2026-12-19 10:00');
  const ds = [['AP1', 0], ['AP1', 1], ['AP1', 2], ['AP2', 3], ['AP2', 72]].map((x, i) => ({ name: 'n' + i, w: { ap: x[0], t: now - x[1] * H } }));
  const w = G.cartWifi(ds.concat([{ name: 'z', w: null }]), ap, 'C204');
  assert.strictEqual(w.status, 'home');
  assert.strictEqual(w.room, 'C204');
  assert.strictEqual(w.n, 3);
  assert.strictEqual(w.of, 4); // 72 小時前那筆不算
  same(w.others, [{ room: 'A212', n: 1 }]);
  assert.strictEqual(G.cartWifi(ds, ap, 'D101').status, 'away');
  assert.strictEqual(G.cartWifi(ds, ap, '').status, 'nohome');
  assert.strictEqual(G.cartWifi([], ap, 'C204').status, 'none');
});

test('每日紀錄：Wi-Fi 夠新用 Wi-Fi、否則用經緯度；前後比較找出換位置的車與離開的平板', () => {
  const now = T('2026-12-19 07:30');
  const p = { cart: 'F車', home: 'C301', status: 'away', nearest: 'D426', away: [{ name: 'F03', m: 70 }],
    wifi: { status: 'away', room: 'D426', at: now - 3 * H, strays: [{ name: 'F18', room: 'B217' }] } };
  const a = G.cartSnapshot(p, now);
  same([a.where, a.source, a.strays], ['D426', 'wifi', [{ name: 'F18', at: 'B217' }]]);
  const b = G.cartSnapshot(Object.assign({}, p, { wifi: Object.assign({}, p.wifi, { at: now - 48 * H }) }), now);
  same([b.where, b.source, b.strays], ['D426', 'gps', [{ name: 'F03', at: '70 m' }]]);
  const home = G.cartSnapshot({ cart: 'A車', home: 'A408', status: 'home', nearest: 'A408', away: [], wifi: { status: 'none' } }, now);
  assert.strictEqual(home.where, 'A408');
  const d = G.diffSnapshots(
    [{ cart: 'F車', where: 'C301', source: 'wifi', strays: [{ name: 'F05', at: '' }] }, { cart: 'A車', where: 'A408', source: 'gps', strays: [] }],
    [{ cart: 'F車', where: 'D426', source: 'wifi', home: 'C301', status: 'away', strays: [{ name: 'F18', at: 'B217' }] },
      { cart: 'A車', where: '立人樓-北-A408', source: 'gps', strays: [{ name: 'A13', at: '39 m' }] }]);
  same(d.carts, [{ cart: 'F車', from: 'C301', to: 'D426', home: 'C301', status: 'away' }]);
  same(d.devices, [{ name: 'F18', cart: 'F車', change: 'left', at: 'B217' }, { name: 'F05', cart: 'F車', change: 'back', at: '' }]);
});

// ---------- 整合：試算表、收集器、通知、過期備案 ----------
function setupSheets() {
  const s = ss.insertSheet(G.SHEET_SETTINGS);
  s.getRange(1, 1, 1, 3).setValues([['設定', '值', '說明']]);
  s.getRange(2, 1, G.SETTING_DEFS.length, 3).setValues(G.SETTING_DEFS.map(r => r.slice()));
  const c = ss.insertSheet(G.SHEET_CARTS);
  c.getRange(1, 1, 1, 4).setValues([['標籤', '顯示名稱', '類型', '排序']]);
  c.getRange(2, 1, G.DEFAULT_CARTS.length, 4).setValues(G.DEFAULT_CARTS.map(r => r.slice()));
  ss.insertSheet(G.SHEET_STATUS).getRange(1, 1, 1, G.STATUS_HEADERS.length).setValues([G.STATUS_HEADERS.slice()]);
  ss.insertSheet(G.SHEET_LOG).getRange(1, 1, 1, 5).setValues([['時間', '來源', '台數', '結果', '說明']]);
  G.setSetting_('收集密鑰', 'secret');
  G.setSetting_('通知信箱', 'admin@example.edu.tw');
}
const post = body => JSON.parse(G.doPost({ postData: { contents: JSON.stringify(body) } }).s);
const dev = (name, labels, bat, last, teacher) => ({ name, labels, bat, last, os: '27.2', model: 'iPad', teacher: !!teacher });
// 收集器每次都送完整清單：fleet 記住每台最新資料，send() 更新後整批送出
const fleet = {};
const send = list => { list.forEach(d => { fleet[d.name] = d; }); return post({ token: 'secret', type: 'devices', devices: Object.values(fleet) }); };

test('doPost：密鑰錯誤拒絕、正確寫入平板狀態', () => {
  setupSheets();
  assert.strictEqual(post({ token: 'x', type: 'devices', devices: [dev('A01S-lres-111eLearning', ['A車'], '1', '2026-12-05 07:50:00')] }).ok, false);
  clock = T('2026-12-05 08:00');
  const r = send([
    dev('A01S-lres-111eLearning', ['A車', '學生機'], '1', '2026-12-05 07:50:00'),
    dev('A02S-lres-111eLearning', ['A車', '學生機'], '0.15', '2026-12-05 07:50:00'),
    dev('Atea-lres-111eLearning', ['A車', '教師機'], '0.3', '2026-12-05 07:40:00', true),
    dev('S54', ['ipad 6th', '待報廢'], '0.1', '2026-12-05 07:40:00'),
  ]);
  assert.strictEqual(r.ok, true);
  assert.strictEqual(r.count, 4);
  const recs = G.readRecords_();
  assert.strictEqual(recs.length, 4);
  const a2 = recs.find(x => x.name.startsWith('A02'));
  assert.strictEqual(a2.bat, 15);
  assert.strictEqual(a2.cart, 'A車');
  assert.strictEqual(a2.slot, '2');
  assert.strictEqual(sheets[G.SHEET_STATUS].get(2, 10) !== '', true);
  assert.strictEqual(props.LAST_SOURCE, 'collector');
});

test('AirWave 匯入：平板還沒有 MAC 時先不匯入', () => {
  const r = G.importAirwave_({ kind: 'clients', clients: [{ mac: 'aabbcc000001', ap: 'AP1', t: 1 }] }, 'c.csv');
  assert.strictEqual(r.ok, false);
  assert.strictEqual(r.retry, true);
  assert.ok(!sheets[G.SHEET_WIFI]);
});

test('通知：新的危險平板寄一封；同樣問題不重複寄；排除標籤不寄', () => {
  assert.strictEqual(mails.length, 1);
  assert.ok(mails[0].subject.indexOf('1 台') >= 0, mails[0].subject);
  assert.ok(mails[0].body.indexOf('A車 2 號') >= 0);
  assert.ok(mails[0].body.indexOf('S54') < 0);
  clock = T('2026-12-05 08:15');
  send([dev('A02S-lres-111eLearning', ['A車'], '0.14', '2026-12-05 08:10:00')]);
  assert.strictEqual(mails.length, 1);
});

test('通知：時段外不寄，進入時段後補寄', () => {
  clock = T('2026-12-05 22:00');
  send([dev('A01S-lres-111eLearning', ['A車'], '0.05', '2026-12-05 21:55:00')]);
  assert.strictEqual(mails.length, 1);
  clock = T('2026-12-06 07:05');
  send([dev('A01S-lres-111eLearning', ['A車'], '0.05', '2026-12-06 07:00:00')]);
  assert.strictEqual(mails.length, 2);
  assert.ok(mails[1].body.indexOf('A車 1 號') >= 0);
});

test('儀表板資料與勾選：勾選後有新回報自動取消', () => {
  clock = T('2026-12-06 07:10');
  const d = G.dashboardData_();
  assert.strictEqual(d.devices.length, 4);
  assert.ok(d.carts.indexOf('A車') === 0);
  assert.strictEqual(d.devices.find(x => x.name === 'S54').status, 'excluded');
  G.setChecked_('A01S-lres-111eLearning', true);
  assert.ok(G.dashboardData_().devices.find(x => x.name.startsWith('A01')).checked);
  clock = T('2026-12-06 07:40');
  send([dev('A01S-lres-111eLearning', ['A車'], '0.9', '2026-12-06 07:35:00')]);
  assert.ok(!G.dashboardData_().devices.find(x => x.name.startsWith('A01')).checked);
});

test('過期：收集器停止 60 分鐘 → 請重新登入；再 24 小時 → 改用手動匯出；恢復 → 寄已恢復', () => {
  const n0 = mails.length;
  clock = T('2026-12-06 08:20'); G.checkHealth_(clock);
  assert.strictEqual(mails.length, n0);
  clock = T('2026-12-06 08:45'); G.checkHealth_(clock);
  assert.strictEqual(mails.length, n0 + 1);
  assert.ok(mails[n0].subject.indexOf('重新登入') >= 0);
  assert.strictEqual(props.HEALTH_STATE, 'expired');
  clock = T('2026-12-07 08:00'); G.checkHealth_(clock);
  assert.strictEqual(mails.length, n0 + 1);
  clock = T('2026-12-07 09:00'); G.checkHealth_(clock);
  assert.strictEqual(mails.length, n0 + 2);
  assert.ok(mails[n0 + 1].subject.indexOf('手動匯出') >= 0);
  assert.ok(mails[n0 + 1].body.indexOf('drive.google.com') >= 0);
  assert.strictEqual(G.dashboardData_().health, 'fallback');
  // 備案期間手動匯入不影響健康狀態
  G.ingest_([dev('A01S-lres-111eLearning', ['A車'], '80%', '2026-12-07 08:30:00')], 'excel', { full: false, note: 'x.xlsx' });
  assert.strictEqual(props.HEALTH_STATE, 'fallback');
  assert.strictEqual(G.dashboardData_().lastSource, 'excel');
  clock = T('2026-12-07 10:00');
  send([dev('A01S-lres-111eLearning', ['A車'], '0.9', '2026-12-07 09:55:00')]);
  assert.strictEqual(props.HEALTH_STATE, 'ok');
  assert.ok(mails[mails.length - 1].subject.indexOf('已恢復') >= 0);
});

test('收集器回報已登出：立刻寄重新登入通知，且只寄一次', () => {
  const n0 = mails.length;
  clock = T('2026-12-07 10:20');
  assert.strictEqual(post({ token: 'secret', type: 'status', loggedIn: false }).ok, true);
  assert.strictEqual(mails.length, n0 + 1);
  assert.ok(mails[n0].body.indexOf('已登出') >= 0);
  post({ token: 'secret', type: 'status', loggedIn: false });
  clock = T('2026-12-07 11:30'); G.checkHealth_(clock);
  assert.strictEqual(mails.length, n0 + 1);
  assert.ok(G.dashboardData_().loginLostAt);
  const log = sheets[G.SHEET_LOG];
  const logouts = [];
  for (let r = 2; r <= log.getLastRow(); r++) if (String(log.get(r, 5)).indexOf('SudoMDM 已登出') === 0) logouts.push(r);
  assert.strictEqual(logouts.length, 1);
});

test('充電車位置：收集器送座標 → 填預定位置 → 校正 → 車移走後顯示離開', () => {
  clock = T('2026-12-08 09:00');
  const bdev = (n, dn, de) => Object.assign(dev('B0' + n + 'S-lres-111eLearning', ['B車', '學生機'], '1', '2026-12-08 08:55:00'),
    { lat: String(at(dn, de)[0]), lng: String(at(dn, de)[1]), mac: 'AA:BB:CC:00:00:0' + n });
  send([bdev(1, 0, 0), bdev(2, 2, 1), bdev(3, -1, 2), bdev(4, 1, -2)]);
  let b1 = G.readRecords_().find(r => r.name.startsWith('B01'));
  assert.ok(b1.g && G.distM(b1.g, BASE) < 0.5);
  assert.strictEqual(b1.g[2], clock);
  assert.strictEqual(b1.mac, 'aabbcc000001');
  // 手動匯出的 Excel 沒有座標 → 保留舊座標
  G.ingest_([dev('B01S-lres-111eLearning', ['B車'], '90%', '2026-12-08 09:10:00')], 'excel', { full: false, note: 'x.xlsx' });
  b1 = G.readRecords_().find(r => r.name.startsWith('B01'));
  assert.ok(b1.g && b1.mac);
  // 預定位置：儀表板填 → 寫在充電車第 5 欄
  G.setCartHome_('B車', 'C204');
  assert.strictEqual(sheets[G.SHEET_CARTS].get(1, 5), '預定位置（教室）');
  assert.strictEqual(sheets[G.SHEET_CARTS].get(3, 5), 'C204');
  assert.throws(() => G.setCartHome_('Z車', 'X'));
  let pb = G.dashboardData_().positions.find(p => p.cart === 'B車');
  assert.strictEqual(pb.status, 'noref');
  assert.strictEqual(pb.home, 'C204');
  assert.ok(!('center' in pb));
  // 校正：目前中心寫進位置參考點
  const r = G.calibrateHomes_();
  assert.strictEqual(r.done.length, 1);
  assert.ok(r.skipped.length === 0);
  assert.strictEqual(G.readRefs_().length, 1);
  assert.strictEqual(G.readRefs_()[0].name, 'C204');
  pb = G.dashboardData_().positions.find(p => p.cart === 'B車');
  assert.strictEqual(pb.status, 'home');
  assert.strictEqual(pb.n, 4);
  // 再校正一次不會重複新增
  G.calibrateHomes_();
  assert.strictEqual(G.readRefs_().length, 1);
  // 車移到 70 公尺外，其中一台留在原地
  clock = T('2026-12-08 10:00');
  send([bdev(1, 70, 0), bdev(2, 72, 1), bdev(3, 69, 2), bdev(4, 1, -2)]);
  pb = G.dashboardData_().positions.find(p => p.cart === 'B車');
  assert.strictEqual(pb.status, 'away');
  assert.ok(pb.homeM >= 66 && pb.homeM <= 74, String(pb.homeM));
  assert.strictEqual(pb.away.length, 1);
  assert.ok(pb.away[0].name.startsWith('B04'));
  assert.strictEqual(pb.movedAt, clock);
});

test('AirWave 匯入：AP 對照 + 用戶端 → 儀表板 Wi-Fi 推算', () => {
  clock = T('2026-12-08 10:30');
  assert.strictEqual(G.importAirwave_({ kind: 'aps', aps: [{ ap: 'AP-022', note: '勤學樓-東-C204', room: 'C204' }, { ap: 'AP-T11', note: '達人樓-南-D321電腦教室', room: 'D321電腦教室' }] }).ok, true);
  assert.strictEqual(G.readApRooms_()['AP-T11'], 'D321電腦教室');
  const cl = [1, 2, 3].map(n => ({ mac: 'aabbcc00000' + n, ap: 'AP-T11', t: T('2026-12-08 10:20') }))
    .concat([{ mac: 'aabbcc000004', ap: 'AP-022', t: T('2026-12-08 10:10') }, { mac: 'aabbcc000004', ap: 'AP-T11', t: T('2026-12-07 10:10') },
      { mac: '112233445566', ap: 'AP-022', t: T('2026-12-08 10:00') }]);
  const r = G.importAirwave_({ kind: 'clients', clients: cl }, 'c.csv');
  assert.strictEqual(r.ok, true);
  const wsh = sheets[G.SHEET_WIFI];
  assert.strictEqual(wsh.getLastRow(), 5); // 只留本校 4 台平板，外部裝置不存
  assert.strictEqual(G.readWifi_()['aabbcc000004'].ap, 'AP-022'); // 同一台取最新
  const pb = G.dashboardData_().positions.find(p => p.cart === 'B車');
  assert.strictEqual(pb.wifi.room, 'D321電腦教室');
  assert.strictEqual(pb.wifi.n, 3);
  assert.strictEqual(pb.wifi.of, 4);
  assert.strictEqual(pb.wifi.status, 'away'); // 預定位置是 C204
  // Wi-Fi 顯示不在預定位置時，校正會跳過這台車
  const cal = G.calibrateHomes_();
  assert.strictEqual(cal.done.length, 0);
  assert.ok(cal.skipped[0].indexOf('D321電腦教室') >= 0, cal.skipped[0]);
  G.setCartHome_('B車', 'D321');
  assert.strictEqual(G.dashboardData_().positions.find(p => p.cart === 'B車').wifi.status, 'home');
  assert.strictEqual(G.calibrateHomes_().done.length, 1);
  assert.ok(G.dashboardData_().wifiAt);
});

test('儀表板上傳 AirWave CSV：存進匯入資料夾並立刻匯入；不是 AirWave 檔就拒絕', () => {
  G.setSetting_('匯入資料夾ID', 'FOLDER');
  clock = T('2026-12-08 11:00');
  assert.throws(() => G.uploadAirwave_('x.csv', '載具名稱,電池\nA01,1'), /不是 AirWave/);
  assert.strictEqual(drive.files.length, 0);
  const ap = '\ufeff"裝置","狀態","註釋"\n"AP-T11","Up","達人樓-南-D321電腦教室"\n"AP-022","Up","勤學樓-東-C204"';
  let r = G.uploadAirwave_('ap_list.csv', ap);
  assert.ok(r.results[0].indexOf('AP 對照 2 台') >= 0, r.results.join());
  const cl = '"使用者名稱","角色","MAC 地址","關聯時間","裝置"\n' +
    [1, 2, 3, 4].map(n => '"u","authenticated","AA:BB:CC:00:00:0' + n + '","12/8/26, 10:50 AM","AP-022"').join('\n');
  r = G.uploadAirwave_('client_all.csv', cl);
  assert.ok(r.results[0].indexOf('4／4') >= 0, r.results.join());
  assert.strictEqual(drive.files.length, 0); // 讀完都移到「已匯入」
  assert.strictEqual(drive.done.length, 2);
  const pb = r.data.positions.find(p => p.cart === 'B車');
  assert.strictEqual(pb.wifi.room, 'C204');
  assert.strictEqual(pb.wifi.status, 'away'); // 預定位置 D321
});

test('每日位置紀錄：過了設定時間記一次、隔天跟前一天比較', () => {
  clock = T('2026-12-08 12:00');
  let r = G.maybeSnapshot_(clock);
  assert.ok(r && r.date === '2026-12-08');
  assert.strictEqual(G.maybeSnapshot_(clock), null); // 同一天不重複
  let mv = G.dashboardData_().moves;
  assert.strictEqual(mv.prevDate, '');
  clock = T('2026-12-09 07:00');
  assert.strictEqual(G.maybeSnapshot_(clock), null); // 還沒到 07:30
  clock = T('2026-12-09 07:45');
  const cl = '"使用者名稱","角色","MAC 地址","關聯時間","裝置"\n' +
    [[1, 'AP-T11'], [2, 'AP-T11'], [3, 'AP-T11'], [4, 'AP-022']].map(x => '"u","a","AA:BB:CC:00:00:0' + x[0] + '","12/9/26, 7:30 AM","' + x[1] + '"').join('\n');
  G.uploadAirwave_('client_all_2.csv', cl);
  r = G.maybeSnapshot_(clock);
  assert.ok(r && r.date === '2026-12-09');
  mv = G.dashboardData_().moves;
  assert.strictEqual(mv.prevDate, '2026-12-08');
  same(mv.carts.map(m => [m.cart, m.from, m.to]), [['B車', 'C204', 'D321電腦教室']]);
  same(mv.devices.map(m => [m.name.slice(0, 3), m.change, m.at]), [['B04', 'left', 'C204']]);
  // 歷史留在「位置紀錄」分頁，新的在上面
  const sh = sheets[G.SHEET_SNAP];
  assert.strictEqual(sh.get(2, 1), '2026-12-09');
  assert.ok(sh.getLastRow() >= 3);
});

test('obsv01 AirWave：密鑰保護、取得 MAC 清單、送回連線資料', () => {
  assert.strictEqual(post({ token: 'x', type: 'airwave-macs' }).ok, false);
  const m = post({ token: 'secret', type: 'airwave-macs' });
  assert.ok(m.ok && m.macs.indexOf('aabbcc000001') >= 0);
  assert.strictEqual(post({ token: 'secret', type: 'airwave', clients: [] }).ok, false);
  clock = T('2026-12-09 08:00');
  const r = post({ token: 'secret', type: 'airwave', clients: [1, 2, 3, 4].map(n => ({ mac: 'AA:BB:CC:00:00:0' + n, ap: 'AP-022', t: T('2026-12-09 07:50') }))
    .concat([{ mac: '11:22:33:44:55:66', ap: 'AP-022', t: 1 }]) });
  assert.strictEqual(r.ok, true);
  assert.ok(r.note.indexOf('4／4') >= 0, r.note);
  const pb = G.dashboardData_().positions.find(p => p.cart === 'B車');
  assert.strictEqual(pb.wifi.room, 'C204');
  assert.strictEqual(pb.wifi.n, 4);
});

test('recompute：改了充電車設定後重新分組', () => {
  const c = sheets[G.SHEET_CARTS];
  c.set(2, 2, 'A 車（一年級）');
  G.recompute_();
  assert.ok(G.readRecords_().filter(r => r.name.startsWith('A')).every(r => r.cart === 'A 車（一年級）'));
});

console.log('\n' + passed + ' tests passed' + (process.exitCode ? ', some FAILED' : ''));
