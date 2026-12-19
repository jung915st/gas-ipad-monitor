// Code.gs — 網頁入口：儀表板（doGet）、收集器送資料（doPost）、儀表板呼叫的函式

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('iPad 電量監控站')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 收集器（Tampermonkey）POST JSON：
//   { token, type: 'devices', version, collectedAt, devices: [{ name, labels, bat, last, os, model, teacher, lat, lng, mac }] }
//   { token, type: 'status', loggedIn: false }
function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: 'bad json' });
  }
  const cfg = readSettings_();
  if (!cfg['收集密鑰'] || body.token !== cfg['收集密鑰']) return json_({ ok: false, error: 'bad token' });
  const now = Date.now();
  if (body.type === 'status') {
    if (body.loggedIn === false) collectorLoggedOut_(now);
    return json_({ ok: true });
  }
  // obsv01 的 AirWave 抓取程式：先要平板 MAC 清單，再送回每台最近連線的 AP
  if (body.type === 'airwave-macs') {
    return json_({ ok: true, macs: readRecords_().map(r => r.mac).filter(Boolean) });
  }
  if (body.type === 'airwave') {
    const clients = (Array.isArray(body.clients) ? body.clients : [])
      .map(c => ({ mac: normMac(c && c.mac), ap: String((c && c.ap) || '').trim(), t: toMs(c && c.t) }))
      .filter(c => c.mac && c.ap);
    if (!clients.length) return json_({ ok: false, error: 'no clients' });
    const r = importAirwave_({ kind: 'clients', clients: clients }, 'obsv01');
    logIngest_('AirWave', clients.length, r.ok, 'obsv01 自動抓取 ' + r.note);
    return json_({ ok: r.ok, note: r.note });
  }
  if (body.type === 'devices') {
    const devices = Array.isArray(body.devices) ? body.devices : [];
    if (!devices.length) return json_({ ok: false, error: 'no devices' });
    const n = ingest_(devices, 'collector', { full: true, note: 'v' + (body.version || '?') });
    return json_({ ok: true, count: n, at: fmtTime(now) });
  }
  return json_({ ok: false, error: 'unknown type' });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---- 儀表板（google.script.run）----

function getDashboard() {
  return dashboardData_();
}

function setChecked(name, checked) {
  return setChecked_(String(name), !!checked);
}

// 儀表板改充電車的「預定位置」，回傳新的儀表板資料
function setCartHome(cart, home) {
  setCartHome_(String(cart), String(home || '').trim().slice(0, 40));
  return dashboardData_();
}

// 儀表板上傳 AirWave CSV（AP 清單或用戶端清單）：先存進匯入資料夾，再立刻執行一次匯入
function uploadAirwave(name, text) {
  return uploadAirwave_(String(name || ''), String(text || ''));
}
