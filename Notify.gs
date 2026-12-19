// Notify.gs — Email 通知：新出現的電量問題、收集器停止（登入過期）、改用手動匯出

function mailTo_(cfg) { return splitList_(cfg['通知信箱']).join(','); }
function dashUrl_() { return webUrl_(); }

function inNotifyHours_(cfg, now) {
  const r = range_(cfg['通知時段'], ['07:00', '17:00']);
  return inWindow(now, r[0], r[1]);
}

// 只在「新出現」的問題寄信；同一台同一種問題不重複寄，解除後再出現才會再寄
function notifyProblems_(records, cfg, now, rules) {
  const props = PropertiesService.getScriptProperties();
  let prev = [];
  try { prev = JSON.parse(props.getProperty('NOTIFIED') || '[]'); } catch (e) { prev = []; }
  const current = [];
  const items = [];
  records.forEach(r => {
    const ev = evaluate(r, now, rules);
    if (!isAlert(ev)) return;
    const key = r.name + ':' + ['danger', 'night', 'consec'].filter(k => ev.flags[k]).join('+');
    current.push(key);
    if (prev.indexOf(key) < 0) items.push({ r: r, ev: ev });
  });
  const to = mailTo_(cfg);
  if (items.length && to && inNotifyHours_(cfg, now)) {
    items.sort((a, b) => compareUrgency(Object.assign({}, a.r, a.ev), Object.assign({}, b.r, b.ev)));
    const lines = items.map(x => '・' + x.r.cart + ' ' + (x.r.slot ? x.r.slot + ' 號' : '') + '（' + x.r.name + '）' +
      (x.r.bat === null ? '' : x.r.bat + '%') + '：' + x.ev.reasons.join('、') + '，回報 ' + fmtTime(x.r.t).slice(5, 16));
    MailApp.sendEmail({
      to: to,
      subject: '[iPad 電量] 新增 ' + items.length + ' 台需要檢查',
      body: '以下平板新出現電量問題，請到充電車檢查充電線與插頭：\n\n' + lines.join('\n') +
        '\n\n儀表板（含今日巡檢清單與列印巡車單）：\n' + dashUrl_() + '\n\n— iPad 電量監控站 v' + APP_VERSION,
    });
    props.setProperty('NOTIFIED', JSON.stringify(current));
  } else {
    // 沒寄（時段外或沒有新問題）：只保留仍存在的，新問題留到通知時段再寄
    props.setProperty('NOTIFIED', JSON.stringify(prev.filter(k => current.indexOf(k) >= 0)));
  }
}

// 每 15 分鐘的排程：檢查收集器是否停止、檢查匯入資料夾
function tick() {
  try { importFromFolder_(); } catch (e) { logIngest_('手動匯出', 0, false, String(e && e.message || e)); }
  checkHealth_(Date.now());
  try { maybeSnapshot_(Date.now()); } catch (e) { console.error('位置紀錄失敗：' + (e && e.message || e)); }
}

// 健康狀態：ok → expired（收集器停止，請重新登入）→ fallback（請改用手動匯出）
function checkHealth_(now) {
  const props = PropertiesService.getScriptProperties();
  const p = props.getProperties();
  if (!p.LAST_COLLECTOR_AT) return; // 收集器還沒送過資料，不檢查
  const cfg = readSettings_();
  const state = p.HEALTH_STATE || 'ok';
  const since = +p.HEALTH_SINCE || now;
  const gapMin = (now - (+p.LAST_COLLECTOR_AT)) / 60000;
  if (state === 'ok' && gapMin > num_(cfg['收集器停止通知(分鐘)'], 60)) {
    sendExpired_(cfg, +p.LAST_COLLECTOR_AT, p.LOGIN_LOST_AT ? '收集器回報 SudoMDM 已登出。' : '');
    props.setProperties({ HEALTH_STATE: 'expired', HEALTH_SINCE: String(now) });
  } else if (state === 'expired' && (now - since) / HOUR_MS > num_(cfg['改用手動匯出(小時)'], 24)) {
    sendFallback_(cfg, +p.LAST_COLLECTOR_AT);
    props.setProperties({ HEALTH_STATE: 'fallback', HEALTH_SINCE: String(now) });
  }
}

// 收集器回報已登出：立刻通知，不必等 60 分鐘
function collectorLoggedOut_(now) {
  const props = PropertiesService.getScriptProperties();
  const p = props.getProperties();
  if (!p.LOGIN_LOST_AT) {
    props.setProperty('LOGIN_LOST_AT', String(now));
    // 記在接收紀錄，方便看出 SudoMDM 登入能維持多久
    logIngest_('收集器', 0, false, 'SudoMDM 已登出' + (p.LAST_COLLECTOR_AT ? '（上次成功 ' + fmtTime(+p.LAST_COLLECTOR_AT) + '）' : ''));
  }
  if ((p.HEALTH_STATE || 'ok') === 'ok' && p.LAST_COLLECTOR_AT) {
    sendExpired_(readSettings_(), +p.LAST_COLLECTOR_AT, '收集器回報 SudoMDM 已登出。');
    props.setProperties({ HEALTH_STATE: 'expired', HEALTH_SINCE: String(now) });
  }
}

function collectorRecovered_(cfg, now) {
  const props = PropertiesService.getScriptProperties();
  const state = props.getProperty('HEALTH_STATE') || 'ok';
  if (state === 'ok') return;
  props.setProperties({ HEALTH_STATE: 'ok', HEALTH_SINCE: String(now) });
  const to = mailTo_(cfg);
  if (to) MailApp.sendEmail({ to: to, subject: '[iPad 電量] 收集器已恢復', body: '收集器在 ' + fmtTime(now) + ' 恢復送出資料，儀表板已回到自動更新。\n' + dashUrl_() });
}

function sendExpired_(cfg, lastAt, why) {
  const to = mailTo_(cfg);
  if (!to) return;
  MailApp.sendEmail({
    to: to,
    subject: '[iPad 電量] 請重新登入 SudoMDM（收集器已停止）',
    body: (why ? why + '\n' : '') + '最後一次收到收集器資料：' + fmtTime(lastAt) + '\n\n' +
      '請到長時間開著的那台電腦：\n1. 打開 Chrome 裡的 SudoMDM 分頁\n2. 輸入帳號密碼並完成滑動驗證\n' +
      '3. 登入後停在後台頁面即可，收集器會自動接著送資料\n\n' +
      '如果那台電腦當機或暫時無法登入，' + num_(cfg['改用手動匯出(小時)'], 24) + ' 小時後會再寄信說明手動匯出 Excel 的備案。\n\n儀表板：' + dashUrl_(),
  });
}

function sendFallback_(cfg, lastAt) {
  const to = mailTo_(cfg);
  if (!to) return;
  let folderUrl = '';
  try { folderUrl = DriveApp.getFolderById(cfg['匯入資料夾ID']).getUrl(); } catch (e) { folderUrl = '（請先執行初始化）'; }
  MailApp.sendEmail({
    to: to,
    subject: '[iPad 電量] 備案：請改用手動匯出 Excel',
    body: '收集器從 ' + fmtTime(lastAt) + ' 起已超過一天沒有資料，儀表板改用手動匯出的資料。\n\n' +
      '任何一台電腦都可以：\n1. 登入 SudoMDM，到「載具 → 載具管理」\n2. 右上角「⋯ → 匯出至 Excel」，至少勾選「標籤、載具名稱、電池、最後上線時間」\n' +
      '3. 把下載的 Excel 檔放進這個雲端硬碟資料夾：\n' + folderUrl + '\n' +
      '4. 15 分鐘內會自動讀取，讀完的檔案會移到「已匯入」子資料夾\n\n' +
      '長開電腦恢復登入後，收集器會自動接手，並寄出「已恢復」通知。\n\n儀表板：' + dashUrl_(),
  });
}
