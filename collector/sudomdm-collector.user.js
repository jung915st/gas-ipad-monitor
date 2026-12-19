// ==UserScript==
// @name         SudoMDM iPad 電量收集器
// @namespace    https://github.com/jung915st/gas-ipad-monitor
// @version      1.3.0
// @description  在已登入的 SudoMDM 後台，每 15 分鐘讀取全部 iPad 的電量與回報時間，送到學校的 Google Apps Script 儀表板
// @match        https://www.sudomdm.com/admin/v5/*
// @grant        GM_xmlhttpRequest
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_registerMenuCommand
// @connect      script.google.com
// @connect      script.googleusercontent.com
// @downloadURL  https://raw.githubusercontent.com/jung915st/gas-ipad-monitor/main/collector/sudomdm-collector.user.js
// @updateURL    https://raw.githubusercontent.com/jung915st/gas-ipad-monitor/main/collector/sudomdm-collector.user.js
// @run-at       document-idle
// @noframes
// ==/UserScript==

// 運作方式
// - 只在 SudoMDM 後台頁面執行。資料是用後台網頁自己的查詢功能（APIManager）讀取，
//   等於有人在後台按「載具管理」，同時也讓登入保持活動。
// - 只送出儀表板需要的欄位：載具名稱、標籤、電量、最後上線時間、iOS 版本、型號、是否老師機。
//   不送學生姓名、序號、IP、Wi-Fi MAC、經緯度。
// - 網址與密鑰存在 Tampermonkey 裡（選單「設定 GAS 網址與密鑰」），不寫在程式裡。
// - 開好幾個 SudoMDM 分頁時，只有一個會送資料（10 分鐘內不重複）。
// - 保持登入：後台的查詢功能、背景讀取首頁都不會延長 SudoMDM 的登入（實測約 2～3 小時被登出），
//   整頁重新整理（F5）才有效，所以已登入時每 30 分鐘自動重新整理一次（選單可改間隔，0 = 關閉）。

(function () {
  'use strict';

  const VERSION = '1.3.0';
  const DEFAULT_RELOAD_MIN = 30;
  const INTERVAL_MIN = 15;
  const MIN_GAP_MIN = 10;
  const PAGE_SIZE = 500;
  const EVT_REQ = 'ipadmon-req';
  const EVT_RES = 'ipadmon-res';

  // ---------- 設定 ----------
  function cfg() {
    return { url: GM_getValue('gasUrl', ''), token: GM_getValue('token', '') };
  }
  GM_registerMenuCommand('設定 GAS 網址與密鑰', () => {
    const url = prompt('GAS 網頁應用程式網址（結尾是 /exec）', cfg().url);
    if (url === null) return;
    const token = prompt('收集密鑰（試算表「設定」分頁的「收集密鑰」）', cfg().token);
    if (token === null) return;
    GM_setValue('gasUrl', url.trim());
    GM_setValue('token', token.trim());
    run(true);
  });
  GM_registerMenuCommand('立即送出一次', () => run(true));
  GM_registerMenuCommand('設定自動重新整理間隔', () => {
    const v = prompt('已登入時每幾分鐘重新整理一次頁面（保持 SudoMDM 登入）。0 = 不自動重新整理', String(reloadMin()));
    if (v === null) return;
    const n = Math.max(0, Math.round(Number(v)));
    if (!isFinite(n)) return;
    GM_setValue('reloadMin', n);
    scheduleReload();
  });
  function reloadMin() {
    const n = Number(GM_getValue('reloadMin', DEFAULT_RELOAD_MIN));
    return isFinite(n) && n >= 0 ? n : DEFAULT_RELOAD_MIN;
  }

  // ---------- 右下角狀態小標籤 ----------
  let badge;
  function show(text, ok) {
    if (!document.body) return;
    if (!badge) {
      badge = document.createElement('div');
      badge.style.cssText = 'position:fixed;right:10px;bottom:10px;z-index:99999;font:12px/1.4 sans-serif;' +
        'padding:4px 10px;border-radius:12px;color:#fff;box-shadow:0 1px 4px rgba(0,0,0,.25);pointer-events:none';
      document.body.appendChild(badge);
    }
    badge.style.background = ok ? '#2e7d32' : '#c62828';
    badge.textContent = '電量收集器：' + text;
  }
  function hm(d) { return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); }

  // ---------- 與頁面溝通（頁面自己的 APIManager 在頁面環境，用事件傳遞 JSON 字串）----------
  function installBridge() {
    if (document.getElementById('ipadmon-bridge')) return;
    const s = document.createElement('script');
    s.id = 'ipadmon-bridge';
    s.textContent = '(' + function (REQ, RES) {
      window.addEventListener(REQ, function (e) {
        var msg = JSON.parse(e.detail);
        function reply(o) { o.id = msg.id; window.dispatchEvent(new CustomEvent(RES, { detail: JSON.stringify(o) })); }
        if (!window.APIManager || !window.APIManager.commonRequest) { reply({ error: 'no-api' }); return; }
        try {
          window.APIManager.commonRequest(msg.params, function (d) {
            reply({ data: typeof d === 'string' ? d : JSON.stringify(d) });
          }, function (x) {
            reply({ error: 'http-' + (x && x.status) });
          });
        } catch (err) { reply({ error: String(err) }); }
      });
    } + ')(' + JSON.stringify(EVT_REQ) + ',' + JSON.stringify(EVT_RES) + ');';
    (document.head || document.documentElement).appendChild(s);
  }

  let seq = 0;
  function api(params) {
    return new Promise((resolve, reject) => {
      const id = ++seq;
      const timer = setTimeout(() => { window.removeEventListener(EVT_RES, onRes); reject(new Error('timeout')); }, 60000);
      function onRes(e) {
        const m = JSON.parse(e.detail);
        if (m.id !== id) return;
        clearTimeout(timer);
        window.removeEventListener(EVT_RES, onRes);
        if (m.error) { reject(new Error(m.error)); return; }
        try { resolve(JSON.parse(m.data)); } catch (err) { reject(new Error('not-json')); }
      }
      window.addEventListener(EVT_RES, onRes);
      window.dispatchEvent(new CustomEvent(EVT_REQ, { detail: JSON.stringify({ id: id, params: params }) }));
    });
  }

  // ---------- 讀取全部平板 ----------
  async function collect() {
    const cat = await api({ requestType: 'DB_CATLIST', dictId: 'device_label', catName: 'device_label', catKey: 'label.lid', catValue: 'name' });
    const labelMap = (cat && cat.data && typeof cat.data === 'object') ? (Array.isArray(cat.data) ? cat.data[0] : cat.data) : {};
    const all = [];
    for (let page = 1; page <= 20; page++) {
      const res = await api({ requestType: 'DB_SELECTs', dictId: 'device', page: page, perPage: PAGE_SIZE, order: ' ' });
      if (!res || !Array.isArray(res.data)) {
        if (page === 1) throw new Error('logged-out');
        break;
      }
      all.push.apply(all, res.data);
      if (res.data.length < PAGE_SIZE) break;
    }
    if (!all.length) throw new Error('logged-out');
    return all
      .filter(x => String(x.is_tv) !== '1')
      .map(x => ({
        name: String(x.DeviceName || '').trim(),
        labels: String(x.ground_lid || '').split(',').map(id => String(labelMap[id.trim()] || '').trim()).filter(Boolean),
        bat: x.BatteryLevel,
        last: x.last_activedate,
        os: x.OSVersion || '',
        model: x.model_name || x.ProductName || '',
        teacher: String(x.is_teacher2) === '1',
        lat: x.lat, lng: x.lng,          // MDM 回報的經緯度（推算充電車位置用）
        mac: x.WiFiMAC || '',            // Wi-Fi MAC（之後對照 AP 連線紀錄用）
      }))
      .filter(x => x.name);
  }

  // ---------- 送到 GAS ----------
  function post(body) {
    const c = cfg();
    return new Promise((resolve, reject) => {
      GM_xmlhttpRequest({
        method: 'POST',
        url: c.url,
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        data: JSON.stringify(Object.assign({ token: c.token, version: VERSION }, body)),
        timeout: 120000,
        onload: r => {
          let j = null;
          try { j = JSON.parse(r.responseText); } catch (e) { j = null; }
          if (j && j.ok) resolve(j);
          else if (j) reject(new Error('GAS：' + j.error));
          else reject(new Error('GAS 回應不是 JSON（HTTP ' + r.status + '），請確認這台電腦的 Chrome 已登入學校 Google 帳號'));
        },
        onerror: () => reject(new Error('連不到 GAS')),
        ontimeout: () => reject(new Error('GAS 逾時')),
      });
    });
  }

  function onLoginPage() {
    return /login\.php/i.test(location.pathname) || !!document.querySelector('input[type=password]');
  }

  let lastLogoutReport = 0;
  let busy = false;
  async function run(force) {
    const c = cfg();
    if (!c.url || !c.token) { show('請在 Tampermonkey 選單設定 GAS 網址與密鑰', false); return; }
    if (onLoginPage()) {
      show('SudoMDM 未登入，請登入', false);
      if (Date.now() - lastLogoutReport > 60 * 60000) {
        lastLogoutReport = Date.now();
        post({ type: 'status', loggedIn: false }).catch(() => {});
      }
      return;
    }
    const lastRun = +GM_getValue('lastRunAt', 0);
    if (!force && Date.now() - lastRun < MIN_GAP_MIN * 60000) return; // 其他分頁剛送過
    GM_setValue('lastRunAt', Date.now());
    busy = true;
    try {
      if (!(await keepAlive())) throw new Error('logged-out');
      installBridge();
      const devices = await collect();
      const r = await post({ type: 'devices', collectedAt: new Date().toISOString(), devices: devices });
      show(hm(new Date()) + ' 已送出 ' + devices.length + ' 台' + (reloadMin() ? '（每 ' + reloadMin() + ' 分重新整理）' : ''), true);
      GM_setValue('lastOkAt', Date.now());
      return r;
    } catch (e) {
      if (['logged-out', 'no-api', 'not-json'].indexOf(String(e.message)) >= 0) {
        show('SudoMDM 可能已登出，請重新整理或登入', false);
        post({ type: 'status', loggedIn: false }).catch(() => {});
      } else {
        show(hm(new Date()) + ' 失敗：' + e.message, false);
      }
    } finally {
      busy = false;
    }
  }

  // ---------- 送資料前確認仍在登入（讀一次後台首頁，被導到登入頁就是已登出）----------
  async function keepAlive() {
    if (onLoginPage()) return true;
    try {
      const r = await fetch('/admin/v5/', { credentials: 'same-origin', cache: 'no-store' });
      const t = await r.text();
      const out = /login\.php/i.test(r.url) || /type=["']?password/i.test(t);
      GM_setValue('lastKeepAliveAt', Date.now());
      return !out;
    } catch (e) {
      return true; // 網路暫時不通，交給下一輪
    }
  }

  // ---------- 定時重新整理（F5）：只在已登入、沒有正在送資料時 ----------
  let reloadTimer = null;
  function scheduleReload() {
    if (reloadTimer) clearTimeout(reloadTimer);
    reloadTimer = null;
    const min = reloadMin();
    if (!min || onLoginPage()) return;
    reloadTimer = setTimeout(function tryReload() {
      if (busy) { reloadTimer = setTimeout(tryReload, 60000); return; }
      if (onLoginPage()) return;
      location.reload();
    }, min * 60000);
  }

  setTimeout(() => run(false), 20 * 1000);
  scheduleReload();
  setInterval(() => run(false), INTERVAL_MIN * 60000);
})();
