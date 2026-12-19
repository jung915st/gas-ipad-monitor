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
    positions: cartPositions_(records, carts, readRefs_(), geoFromSettings_(cfg)),
  };
}

// 各車位置（給儀表板，不含座標）
function cartPositions_(records, carts, refs, geo) {
  return carts.slice().sort((a, b) => a.order - b.order).map(c => {
    const mine = records.filter(r => r.cart === c.name && !r.excluded);
    const pos = cartPosition(mine, geo);
    const loc = locateCart(pos, c.home, refs, geo);
    return {
      cart: c.name, home: c.home, total: mine.length, n: pos.n, inliers: pos.inliers, spreadM: pos.spreadM,
      away: pos.away, movedAt: pos.movedAt, status: loc.status, homeM: loc.homeM, nearest: loc.nearest, nearestM: loc.nearestM,
    };
  });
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
    readCarts_().forEach(c => {
      if (!c.home) return;
      const pos = cartPosition(records.filter(r => r.cart === c.name && !r.excluded), geo);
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
