// Store.gs — 寫入「平板狀態」、接收紀錄、儀表板資料

const DATA_COL = STATUS_HEADERS.length; // 最後一欄存程式用 JSON

function readRecords_() {
  const sh = sheet_(SHEET_STATUS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, DATA_COL).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => {
      let d = {};
      try { d = JSON.parse(r[DATA_COL - 1] || '{}'); } catch (e) { d = {}; }
      return {
        name: String(r[0]).trim(), cart: String(r[1]), slot: String(r[2]),
        kind: r[3] === '教師' ? 'teacher' : 'student',
        bat: r[4] === '' ? null : Number(r[4]),
        t: d.t || toMs(r[5]), os: String(r[6]), model: String(r[7]),
        labels: String(r[8]).split('、').map(s => s.trim()).filter(Boolean),
        excluded: !!d.x, history: d.h || [], checkedAt: d.c || null, g: d.g || null, mac: d.m || '',
        source: String(r[12]), receivedAt: d.r || toMs(r[13]),
      };
    });
}

function writeRecords_(records, now, rules) {
  const sh = sheet_(SHEET_STATUS);
  const rows = records.slice().sort((a, b) =>
    String(a.cart).localeCompare(String(b.cart)) || (parseInt(a.slot, 10) || 999) - (parseInt(b.slot, 10) || 999) ||
    String(a.name).localeCompare(String(b.name))
  ).map(r => {
    const ev = evaluate(r, now, rules);
    return [r.name, r.cart, r.slot, r.kind === 'teacher' ? '教師' : '學生',
      r.bat === null || r.bat === undefined ? '' : String(r.bat), fmtTime(r.t), r.os, r.model, (r.labels || []).join('、'),
      STATUS_LABEL[ev.status], ev.reasons.join('；'), r.checkedAt ? fmtTime(r.checkedAt) : '',
      r.source === 'excel' ? '手動匯出' : '收集器', fmtTime(r.receivedAt),
      JSON.stringify({ t: r.t, h: r.history, c: r.checkedAt || undefined, x: r.excluded ? 1 : undefined, r: r.receivedAt,
        g: r.g || undefined, m: r.mac || undefined })];
  });
  const old = sh.getLastRow() - 1;
  if (old > 0) sh.getRange(2, 1, old, DATA_COL).clearContent();
  if (rows.length) {
    const rg = sh.getRange(2, 1, rows.length, DATA_COL);
    rg.setNumberFormat('@');
    rg.setValues(rows);
  }
}

function logIngest_(source, count, ok, note) {
  const sh = sheet_(SHEET_LOG);
  if (!sh) return;
  sh.insertRowAfter(1);
  sh.getRange(2, 1, 1, 5).setValues([[fmtTime(Date.now()), source, count, ok ? '成功' : '失敗', note || '']]);
  if (sh.getLastRow() > LOG_MAX_ROWS + 1) sh.deleteRows(LOG_MAX_ROWS + 2, sh.getLastRow() - LOG_MAX_ROWS - 1);
}

// devices: 收集器或 Excel 的原始陣列；source: 'collector' | 'excel'
function ingest_(devices, source, meta) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const now = Date.now();
    const cfg = readSettings_();
    const rules = rulesFromSettings_(cfg);
    const records = mergeDevices(readRecords_(), devices, {
      source: source, now: now, full: !!(meta && meta.full), rules: rules,
      carts: readCarts_(), exclude: splitList_(cfg['排除標籤']),
    });
    writeRecords_(records, now, rules);
    const props = PropertiesService.getScriptProperties();
    props.setProperties({ LAST_INGEST_AT: String(now), LAST_SOURCE: source });
    if (source === 'collector') {
      props.setProperty('LAST_COLLECTOR_AT', String(now));
      props.deleteProperty('LOGIN_LOST_AT');
      collectorRecovered_(cfg, now);
    }
    logIngest_(source === 'excel' ? '手動匯出' : '收集器', devices.length, true, (meta && meta.note) || '');
    notifyProblems_(records, cfg, now, rules);
    return records.length;
  } finally {
    lock.releaseLock();
  }
}

// 依目前設定重新分組與計算（改了「充電車」或門檻之後用）
function recompute_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const now = Date.now();
    const cfg = readSettings_();
    const rules = rulesFromSettings_(cfg);
    const carts = readCarts_();
    const exclude = splitList_(cfg['排除標籤']);
    const records = readRecords_().map(r => Object.assign(r, assignCart(r, carts, exclude), { teacher: r.kind === 'teacher' }));
    writeRecords_(records, now, rules);
  } finally {
    lock.releaseLock();
  }
}

// 儀表板資料
function dashboardData_() {
  const now = Date.now();
  const cfg = readSettings_();
  const rules = rulesFromSettings_(cfg);
  const props = PropertiesService.getScriptProperties().getProperties();
  const carts = readCarts_();
  const records = readRecords_();
  const devices = records.map(r => {
    const ev = evaluate(r, now, rules);
    return {
      name: r.name, cart: r.cart, slot: r.slot, kind: r.kind, bat: r.bat, t: r.t, os: r.os, model: r.model,
      labels: r.labels, status: ev.status, flags: ev.flags, reasons: ev.reasons,
      checked: !!r.checkedAt, checkedAt: r.checkedAt, source: r.source,
      hist: (r.history || []).slice(-40),
    };
  });
  let folderUrl = '';
  try { if (cfg['匯入資料夾ID']) folderUrl = DriveApp.getFolderById(cfg['匯入資料夾ID']).getUrl(); } catch (e) { folderUrl = ''; }
  return {
    version: APP_VERSION,
    school: cfg['學校名稱'] || '',
    now: now,
    lastIngestAt: +props.LAST_INGEST_AT || null,
    lastSource: props.LAST_SOURCE || '',
    lastCollectorAt: +props.LAST_COLLECTOR_AT || null,
    loginLostAt: +props.LOGIN_LOST_AT || null,
    health: props.HEALTH_STATE || 'ok',
    healthSince: +props.HEALTH_SINCE || null,
    folderUrl: folderUrl,
    rules: Object.assign({}, DEFAULT_RULES, rules),
    carts: carts.slice().sort((a, b) => a.order - b.order).map(c => c.name),
    devices: devices,
    geo: geoFromSettings_(cfg),
    positions: cartPositions_(records, carts, readRefs_(), geoFromSettings_(cfg), readWifi_(), readApRooms_()),
    wifiAt: +props.WIFI_IMPORT_AT || null,
    moves: latestMoves_(),
    snapTime: String(cfg['位置紀錄時間'] || '07:30'),
  };
}

// 各車位置（給儀表板，不含座標）
function cartPositions_(records, carts, refs, geo, wifi, apRoom) {
  return carts.slice().sort((a, b) => a.order - b.order).map(c => {
    const mine = records.filter(r => r.cart === c.name && !r.excluded);
    const pos = cartPosition(mine, geo);
    const loc = locateCart(pos, c.home, refs, geo);
    const wf = cartWifi(mine.map(r => ({ name: r.name, w: (wifi || {})[r.mac] || null })), apRoom, c.home);
    return {
      cart: c.name, home: c.home, total: mine.length, n: pos.n, inliers: pos.inliers, spreadM: pos.spreadM,
      away: pos.away, movedAt: pos.movedAt, status: loc.status, homeM: loc.homeM, nearest: loc.nearest, nearestM: loc.nearestM,
      wifi: wf,
    };
  });
}

// AirWave 匯出檔：AP 清單 → 「AP 對照」；用戶端清單 → 只留本校平板 → 「Wi-Fi 連線」
// 回傳 { ok, note }；平板還沒有 MAC（收集腳本舊版）時 ok=false、retry=true，檔案留在資料夾下次再試
function importAirwave_(aw, fileName) {
  if (aw.kind === 'aps') {
    replaceSheet_(SHEET_APS, AP_HEADERS, aw.aps.map(a => [a.ap, a.note, a.room]));
    return { ok: true, note: 'AP 對照 ' + aw.aps.length + ' 台' };
  }
  const records = readRecords_().filter(r => r.mac);
  if (!records.length) return { ok: false, retry: true, note: '平板還沒有 Wi-Fi MAC，請先把收集腳本更新到 v1.3.0' };
  const byMac = {};
  aw.clients.forEach(c => { if (!byMac[c.mac] || (c.t || 0) > (byMac[c.mac].t || 0)) byMac[c.mac] = c; });
  const apRoom = readApRooms_();
  const rows = records.filter(r => byMac[r.mac]).sort((a, b) => a.name.localeCompare(b.name)).map(r => {
    const c = byMac[r.mac];
    return [r.name, r.mac, c.ap, apRoom[c.ap] || '', c.t ? fmtTime(c.t) : ''];
  });
  replaceSheet_(SHEET_WIFI, WIFI_HEADERS, rows);
  PropertiesService.getScriptProperties().setProperties({ WIFI_IMPORT_AT: String(Date.now()) });
  return { ok: true, note: 'Wi-Fi 連線：' + rows.length + '／' + records.length + ' 台平板有對到' };
}

// 儀表板改「預定位置」
function setCartHome_(cart, home) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    ensureGeoSheets_();
    const sh = sheet_(SHEET_CARTS);
    const n = sh.getLastRow() - 1;
    const rows = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
    for (let i = 0; i < rows.length; i++) {
      if (cartRow_(rows[i]).name === cart) {
        sh.getRange(i + 2, 5).setValue(home);
        return { ok: true, cart: cart, home: home };
      }
    }
    throw new Error('找不到充電車：' + cart);
  } finally {
    lock.releaseLock();
  }
}

// 每台車目前中心 → 寫成它預定位置的參考點
function calibrateHomes_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    ensureGeoSheets_();
    const cfg = readSettings_();
    const geo = geoFromSettings_(cfg);
    const records = readRecords_();
    const sh = sheet_(SHEET_REFS);
    const n = sh.getLastRow() - 1;
    const names = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
    const done = [], skipped = [];
    const wifi = readWifi_(), apRoom = readApRooms_();
    readCarts_().forEach(c => {
      if (!c.home) return;
      const mine = records.filter(r => r.cart === c.name && !r.excluded);
      // Wi-Fi 顯示車不在預定位置 → 不校正，免得把別處的座標記成預定位置
      const wf = cartWifi(mine.map(r => ({ name: r.name, w: wifi[r.mac] || null })), apRoom, c.home);
      if (wf.status === 'away') { skipped.push(c.name + '（Wi-Fi 顯示在 ' + wf.room + '）'); return; }
      const pos = cartPosition(mine, geo);
      if (!pos.center) { skipped.push(c.name + '（座標不足）'); return; }
      const row = [c.home, pos.center[0], pos.center[1], '校正：' + c.name + '（' + pos.inliers + ' 台）', fmtTime(Date.now())];
      const i = names.indexOf(c.home);
      if (i >= 0) sh.getRange(i + 2, 1, 1, 5).setValues([row]);
      else { sh.appendRow(row); names.push(c.home); }
      done.push(c.name + '→' + c.home);
    });
    return { done: done, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

function setChecked_(name, checked) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const now = Date.now();
    const cfg = readSettings_();
    const records = readRecords_();
    const r = records.find(x => x.name === name);
    if (!r) throw new Error('找不到平板：' + name);
    r.checkedAt = checked ? now : null;
    writeRecords_(records, now, rulesFromSettings_(cfg));
    return r.checkedAt;
  } finally {
    lock.releaseLock();
  }
}

// ---------- 每日位置紀錄 ----------

function readSnapshots_() {
  const sh = sheet_(SHEET_SNAP);
  const byDate = {};
  if (!sh || sh.getLastRow() < 2) return { dates: [], byDate: byDate };
  sh.getRange(2, 1, sh.getLastRow() - 1, SNAP_HEADERS.length).getValues().forEach(r => {
    const date = String(r[0]).trim();
    if (!date) return;
    (byDate[date] = byDate[date] || { time: String(r[1]), list: [] }).list.push({
      cart: String(r[2]), home: String(r[3]), where: String(r[4]),
      source: String(r[5]) === 'Wi-Fi' ? 'wifi' : String(r[5]) === '經緯度' ? 'gps' : '', status: String(r[6]),
      strays: String(r[8]).split('、').filter(Boolean).map(x => { const i = x.lastIndexOf('@'); return i < 0 ? { name: x, at: '' } : { name: x.slice(0, i), at: x.slice(i + 1) }; }),
    });
  });
  return { dates: Object.keys(byDate).sort(), byDate: byDate };
}

// 記錄今天（同一天再記會覆蓋），回傳 { date, count, diff }
function takeSnapshot_(now) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cfg = readSettings_();
    const date = fmtTime(now).slice(0, 10), time = fmtTime(now).slice(11, 16);
    const snaps = cartPositions_(readRecords_(), readCarts_(), readRefs_(), geoFromSettings_(cfg), readWifi_(), readApRooms_())
      .filter(p => p.total > 0).map(p => cartSnapshot(p, now));
    const old = readSnapshots_();
    const keepFrom = fmtTime(now - SNAP_KEEP_DAYS * 86400000).slice(0, 10);
    const rows = [];
    old.dates.filter(d => d !== date && d >= keepFrom).forEach(d => old.byDate[d].list.forEach(s => rows.push(snapRow_(d, old.byDate[d].time, s))));
    snaps.forEach(s => rows.push(snapRow_(date, time, s)));
    rows.sort((a, b) => (b[0] + b[1]).localeCompare(a[0] + a[1])); // 新的在上面
    replaceSheet_(SHEET_SNAP, SNAP_HEADERS, rows);
    PropertiesService.getScriptProperties().setProperty('SNAPSHOT_DATE', date);
    const prevDate = old.dates.filter(d => d < date).pop();
    return { date: date, count: snaps.length, diff: diffSnapshots(prevDate ? old.byDate[prevDate].list : [], snaps) };
  } finally {
    lock.releaseLock();
  }
}

function snapRow_(date, time, s) {
  const SRC = { wifi: 'Wi-Fi', gps: '經緯度' };
  const ST = { home: '在預定位置', away: '不在預定位置', nohome: '沒填預定位置', noref: '預定位置未校正', unknown: '資料不足' };
  return [date, time, s.cart, s.home, s.where, SRC[s.source] || '', ST[s.status] || s.status, String((s.strays || []).length),
    (s.strays || []).map(x => x.name + (x.at ? '@' + x.at : '')).join('、')];
}

// 排程呼叫：過了設定時間、今天還沒記錄 → 記錄一次
function maybeSnapshot_(now) {
  const cfg = readSettings_();
  const t = range_('00:00-' + (cfg['位置紀錄時間'] || '07:30'), ['00:00', '07:30'])[1];
  const today = fmtTime(now).slice(0, 10);
  if (PropertiesService.getScriptProperties().getProperty('SNAPSHOT_DATE') === today) return null;
  if (localMinuteOfDay(now) < hmToMin_(t)) return null;
  return takeSnapshot_(now);
}

// 儀表板：最新一次跟前一次比較
function latestMoves_() {
  const s = readSnapshots_();
  if (!s.dates.length) return null;
  const date = s.dates[s.dates.length - 1], prev = s.dates[s.dates.length - 2];
  const cur = s.byDate[date].list;
  const diff = prev ? diffSnapshots(s.byDate[prev].list, cur) : { carts: [], devices: [] };
  return { date: date, time: s.byDate[date].time, prevDate: prev || '', carts: diff.carts, devices: diff.devices,
    awayCarts: cur.filter(x => x.status === '不在預定位置').map(x => ({ cart: x.cart, where: x.where, home: x.home })),
    strayCount: cur.reduce((n, x) => n + x.strays.length, 0) };
}
