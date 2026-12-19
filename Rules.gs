// Rules.gs — 電量判斷規則與資料整理（純函式，不呼叫任何 Apps Script 服務，Node 測試直接載入）
//
// 時間一律存成毫秒（epoch ms）；SudoMDM 的時間字串是臺北時間 'yyyy-MM-dd HH:mm:ss'。

const HOUR_MS = 3600 * 1000;
const TZ_OFFSET_MIN = 8 * 60; // Asia/Taipei，沒有日光節約時間

const DEFAULT_RULES = {
  dangerBelow: 20,      // 低於 20% → 危險
  lowBelow: 50,         // 20–49% → 偏低
  nightBelow: 80,       // 學生機半夜回報低於 80% → 可能沒充電
  nightStart: '00:00',
  nightEnd: '07:30',
  recoverDelta: 2,      // 比半夜最低點高 2% 以上才算有充到電
  consecHours: 2,       // 連續低電量：與至少 2 小時前的回報比較
  staleHours: 72,       // 超過 72 小時沒回報 → 久未回報
  historyDays: 14,      // 每台保留 14 天
  historyMax: 80,       // 最多 80 筆
};

const STATUS_LABEL = { ok: '正常', low: '偏低', danger: '危險', check: '待查', stale: '久未回報', excluded: '排除' };
const STATUS_ORDER = { danger: 0, check: 1, low: 2, stale: 3, ok: 4, excluded: 5 };

// ---------- 時間 ----------

// 'yyyy-MM-dd HH:mm[:ss]'（臺北時間）、ISO 字串、Date 或毫秒 → 毫秒；無法辨識回傳 null
function toMs(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isFinite(v) && v > 0 ? v : null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    const t = v.getTime();
    return isNaN(t) ? null : t;
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (m) {
    const utc = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0));
    return utc - TZ_OFFSET_MIN * 60000;
  }
  const t = Date.parse(s);
  return isNaN(t) ? null : t;
}

// 毫秒 → 臺北時間 'yyyy-MM-dd HH:mm:ss'
function fmtTime(ms) {
  if (!ms) return '';
  return new Date(ms + TZ_OFFSET_MIN * 60000).toISOString().slice(0, 19).replace('T', ' ');
}

function hmToMin_(hm) {
  const m = String(hm || '').match(/^(\d{1,2}):(\d{2})$/);
  return m ? (+m[1]) * 60 + (+m[2]) : null;
}

// 該時刻在臺北時間的「一天中的第幾分鐘」
function localMinuteOfDay(ms) {
  const min = Math.floor(ms / 60000) + TZ_OFFSET_MIN;
  return ((min % 1440) + 1440) % 1440;
}

function inWindow(ms, startHm, endHm) {
  const m = localMinuteOfDay(ms);
  const a = hmToMin_(startHm), b = hmToMin_(endHm);
  if (a === null || b === null) return false;
  return a <= b ? (m >= a && m < b) : (m >= a || m < b); // 支援跨午夜，例如 22:00–06:00
}

// ---------- 電量與歷史 ----------

// 0–1 的小數（SudoMDM 原始值）或 0–100、'85%' → 0–100 整數；無法辨識回傳 null
function parseBattery(v) {
  if (v === null || v === undefined || v === '') return null;
  let pct = false;
  let n;
  if (typeof v === 'number') n = v;
  else {
    const s = String(v).trim();
    pct = s.indexOf('%') >= 0;
    n = parseFloat(s.replace('%', ''));
  }
  if (!isFinite(n)) return null;
  if (!pct && n <= 1) n = n * 100;
  return Math.max(0, Math.min(100, Math.round(n)));
}

// 加入一筆回報（同一時間不重複），並依天數與筆數裁切；回傳新陣列
function addPoint(history, t, bat, now, rules) {
  const r = Object.assign({}, DEFAULT_RULES, rules || {});
  const h = (history || []).slice();
  if (t && bat !== null && bat !== undefined) {
    const last = h[h.length - 1];
    if (!last || t > last[0]) h.push([t, bat]);
    else if (t === last[0]) h[h.length - 1] = [t, bat];
  }
  const since = now - r.historyDays * 24 * HOUR_MS;
  const kept = h.filter(p => p[0] >= since);
  return kept.slice(Math.max(0, kept.length - r.historyMax));
}

// ---------- 判斷 ----------

// rec: { kind: 'student'|'teacher', bat, t, history: [[ms, bat], ...], excluded }
// 回傳 { status, flags: {danger, low, night, consec, stale}, reasons: [...] }
function evaluate(rec, now, rules) {
  const r = Object.assign({}, DEFAULT_RULES, rules || {});
  const f = { danger: false, low: false, night: false, consec: false, stale: false };
  const reasons = [];
  const hist = rec.history || [];
  const bat = rec.bat;

  if (!rec.t || now - rec.t > r.staleHours * HOUR_MS) {
    f.stale = true;
    reasons.push(rec.t ? '超過 ' + r.staleHours + ' 小時沒回報' : '沒有回報紀錄');
  } else if (bat !== null && bat !== undefined) {
    if (bat < r.dangerBelow) { f.danger = true; reasons.push('電量低於 ' + r.dangerBelow + '%'); }
    else if (bat < r.lowBelow) { f.low = true; reasons.push('電量偏低'); }

    if (rec.kind !== 'teacher') {
      // 半夜沒充飽：最近 24 小時內、半夜時段的回報有低於門檻，而且之後沒有回升
      const night = hist.filter(p => now - p[0] <= 24 * HOUR_MS && inWindow(p[0], r.nightStart, r.nightEnd));
      if (night.some(p => p[1] < r.nightBelow)) {
        const min = Math.min.apply(null, night.map(p => p[1]));
        if (bat < min + r.recoverDelta) {
          f.night = true;
          reasons.push('半夜回報 ' + min + '%，沒有充到電');
        }
      }
      // 連續低電量：最新一筆與至少 N 小時前的一筆都低於偏低門檻，且沒有回升
      const latest = hist[hist.length - 1];
      if (latest && latest[0] === rec.t) {
        let earlier = null;
        for (let i = hist.length - 2; i >= 0; i--) {
          if (hist[i][0] <= latest[0] - r.consecHours * HOUR_MS) { earlier = hist[i]; break; }
        }
        if (earlier && earlier[1] < r.lowBelow && latest[1] < r.lowBelow && latest[1] <= earlier[1]) {
          f.consec = true;
          reasons.push('連續低電量沒有回升');
        }
      }
    }
  }

  let status;
  if (rec.excluded) status = 'excluded';
  else if (f.stale) status = 'stale';
  else if (f.danger) status = 'danger';
  else if (f.night || f.consec) status = 'check';
  else if (f.low) status = 'low';
  else status = 'ok';
  return { status: status, flags: f, reasons: reasons };
}

// 今天要去檢查的平板（不含久未回報與排除）
function needsCheck(status) {
  return status === 'danger' || status === 'check' || status === 'low';
}

// 需要寄信通知的問題（危險、半夜沒充飽、連續低電量）
function isAlert(ev) {
  return !!(ev && ev.status !== 'excluded' && ev.status !== 'stale' &&
    (ev.flags.danger || ev.flags.night || ev.flags.consec));
}

// ---------- 充電車分組 ----------

// carts: [{ label, name, kind, order }]；exclude: ['故障移出', ...]
function assignCart(dev, carts, exclude) {
  const labels = (dev.labels || []).map(s => String(s).trim().toLowerCase());
  const name = String(dev.name || '');
  const sorted = (carts || []).slice().sort((a, b) => (a.order || 0) - (b.order || 0));
  let cart = sorted.find(c => labels.indexOf(String(c.label).trim().toLowerCase()) >= 0);
  if (!cart) {
    const m = name.match(/^([A-H])(?:\d{1,2}S|tea)\b/i) || name.match(/^([A-H])(?:\d{1,2}S|tea)-/i);
    if (m) cart = sorted.find(c => String(c.label).trim().toUpperCase() === m[1].toUpperCase() + '車');
  }
  const teacher = !!dev.teacher || labels.indexOf('教師機') >= 0 || /^[A-H]?tea\b|^[A-H]?tea-/i.test(name);
  let slot = '';
  let m;
  if (teacher) slot = '師';
  else if ((m = name.match(/^[A-H](\d{1,2})S/i))) slot = String(+m[1]);
  else if ((m = name.match(/(\d+)\D*$/))) slot = String(+m[1]);
  const ex = (exclude || []).map(s => String(s).trim().toLowerCase()).filter(Boolean);
  return {
    cart: cart ? (cart.name || cart.label) : '未分車',
    kind: teacher ? 'teacher' : 'student',
    slot: slot,
    excluded: labels.some(l => ex.indexOf(l) >= 0),
  };
}

// ---------- 合併收到的資料 ----------

// 收集器或 Excel 的一台 → 統一格式
function normalizeIncoming(d) {
  return {
    name: String((d && d.name) || '').trim(),
    labels: Array.isArray(d && d.labels) ? d.labels.map(s => String(s).trim()).filter(Boolean) : [],
    bat: parseBattery(d && d.bat),
    t: toMs(d && d.last),
    os: String((d && d.os) || ''),
    model: String((d && d.model) || ''),
    teacher: !!(d && d.teacher),
    g: parseLatLng(d && d.lat, d && d.lng),
    mac: normMac(d && d.mac),
  };
}

// 經緯度 → [lat, lng]（6 位小數，約 0.1 公尺）；沒有或不合理就回 null
function parseLatLng(lat, lng) {
  if (lat === null || lat === undefined || lat === '' || lng === null || lng === undefined || lng === '') return null;
  const a = Number(lat), b = Number(lng);
  if (!isFinite(a) || !isFinite(b) || Math.abs(a) > 90 || Math.abs(b) > 180 || (a === 0 && b === 0)) return null;
  return [Math.round(a * 1e6) / 1e6, Math.round(b * 1e6) / 1e6];
}

// existing: 目前的紀錄陣列；incoming: 原始資料陣列
// opts: { source, now, full, rules, carts, exclude }
// full=true 表示這份是完整清單，不在清單裡的平板會移除
function mergeDevices(existing, incoming, opts) {
  const now = opts.now;
  const byName = {};
  (existing || []).forEach(r => { byName[r.name] = r; });
  const seen = {};
  const out = [];
  (incoming || []).map(normalizeIncoming).forEach(d => {
    if (!d.name || seen[d.name]) return;
    seen[d.name] = true;
    const old = byName[d.name] || {};
    const place = assignCart(d, opts.carts, opts.exclude);
    // 回報時間沒有比舊的新，就沿用舊資料（避免較舊的 Excel 蓋掉新資料）
    const newer = d.t && (!old.t || d.t >= old.t);
    const t = newer ? d.t : old.t || d.t || null;
    const bat = newer ? d.bat : (old.bat !== undefined ? old.bat : d.bat);
    const history = addPoint(old.history || [], newer ? d.t : null, newer ? d.bat : null, now, opts.rules);
    let checkedAt = old.checkedAt || null;
    if (checkedAt && t && t > checkedAt) checkedAt = null; // 有新的回報 → 勾選自動取消
    // 位置：g = [lat, lng, 座標最後變動時間]；這次沒座標（例如 Excel）就沿用舊的
    let g = old.g || null;
    if (d.g) g = (old.g && old.g[0] === d.g[0] && old.g[1] === d.g[1]) ? old.g : [d.g[0], d.g[1], now];
    out.push({
      name: d.name, cart: place.cart, slot: place.slot, kind: place.kind, excluded: place.excluded,
      bat: bat === undefined ? null : bat, t: t, os: d.os || old.os || '', model: d.model || old.model || '',
      labels: d.labels.length ? d.labels : (old.labels || []),
      history: history, checkedAt: checkedAt, g: g, mac: d.mac || old.mac || '',
      source: newer ? opts.source : (old.source || opts.source),
      receivedAt: now,
    });
  });
  if (!opts.full || !out.length) {
    (existing || []).forEach(r => {
      if (seen[r.name]) return;
      out.push(Object.assign({}, r, { history: addPoint(r.history || [], null, null, now, opts.rules) }));
    });
  }
  return out;
}

// ---------- 充電車位置 ----------

const DEFAULT_GEO = { awayM: 30, homeM: 25, minDevices: 3 };

// 兩點距離（公尺）；a、b = [lat, lng]。校園範圍用平面近似即可
function distM(a, b) {
  const R = 6371000, rad = Math.PI / 180;
  const x = (b[1] - a[1]) * rad * Math.cos((a[0] + b[0]) / 2 * rad);
  const y = (b[0] - a[0]) * rad;
  return Math.sqrt(x * x + y * y) * R;
}

function median_(arr) {
  const s = arr.slice().sort((p, q) => p - q);
  const n = s.length;
  return n ? (n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2) : null;
}

// 一台車的平板 → 車的中心（中位數，先剔除離群再算一次）與不在車上的平板
// devices: [{ name, g:[lat,lng,...] }]；opt.awayM 離中心超過幾公尺算「不在車上」
function cartPosition(devices, opt) {
  const o = Object.assign({}, DEFAULT_GEO, opt || {});
  const pts = (devices || []).filter(d => d.g && isFinite(d.g[0]) && isFinite(d.g[1]));
  if (pts.length < o.minDevices) return { n: pts.length, center: null, inliers: 0, spreadM: null, away: [], movedAt: null };
  const mid = list => [median_(list.map(d => d.g[0])), median_(list.map(d => d.g[1]))];
  let c = mid(pts);
  const near = pts.filter(d => distM(c, d.g) <= o.awayM);
  if (near.length >= o.minDevices) c = mid(near);
  const inl = pts.filter(d => distM(c, d.g) <= o.awayM);
  const away = pts.filter(d => distM(c, d.g) > o.awayM)
    .map(d => ({ name: d.name, m: Math.round(distM(c, d.g)) }))
    .sort((p, q) => q.m - p.m);
  const moved = inl.map(d => d.g[2]).filter(Boolean);
  return {
    n: pts.length, center: [Math.round(c[0] * 1e6) / 1e6, Math.round(c[1] * 1e6) / 1e6],
    inliers: inl.length,
    spreadM: Math.round(median_(inl.map(d => distM(c, d.g))) || 0),
    away: away,
    movedAt: moved.length ? Math.max.apply(null, moved) : null,
  };
}

// 車的中心 → 跟預定位置、參考點比較
// refs: [{ name, g:[lat,lng] }]（試算表「位置參考點」）；home: 預定位置名稱
// 回傳 status：home（在預定位置）、away（離開預定位置）、nohome（沒填預定位置）、noref（預定位置還沒校正座標）、unknown（座標不足）
function locateCart(pos, home, refs, opt) {
  const o = Object.assign({}, DEFAULT_GEO, opt || {});
  const out = { status: 'unknown', homeM: null, nearest: '', nearestM: null };
  if (!pos || !pos.center) return out;
  const list = (refs || []).filter(r => r && r.name && r.g)
    .map(r => ({ name: r.name, m: distM(pos.center, r.g) })).sort((p, q) => p.m - q.m);
  if (list.length) { out.nearest = list[0].name; out.nearestM = Math.round(list[0].m); }
  const h = String(home || '').trim();
  if (!h) { out.status = 'nohome'; return out; }
  const ref = list.filter(r => r.name === h)[0];
  if (!ref) { out.status = 'noref'; return out; }
  out.homeM = Math.round(ref.m);
  out.status = ref.m <= o.homeM ? 'home' : 'away';
  return out;
}

// ---------- AirWave（Wi-Fi 連線的 AP → 教室）----------

const DEFAULT_WIFI = { windowHours: 24 };

function normMac(v) {
  const h = String(v || '').toLowerCase().replace(/[^0-9a-f]/g, '');
  return h.length === 12 ? h : '';
}

// AirWave 時間「12/19/26, 10:27 AM」（臺北時間）→ ms
function parseAwTime(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return toMs(v);
  const m = String(v || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4}),?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AP]M)?$/i);
  if (!m) return toMs(v);
  let h = +m[4];
  if (m[7]) { const pm = m[7].toUpperCase() === 'PM'; if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12; }
  const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
  const pad = n => String(n).padStart(2, '0');
  return toMs(y + '-' + pad(m[1]) + '-' + pad(m[2]) + ' ' + pad(h) + ':' + m[5] + ':' + (m[6] || '00'));
}

// 教室代號：「勤學樓-東-C204」→ C204；「D321電腦教室」→ D321；沒有代號就整段
function roomCode(v) {
  const s = String(v || '').trim();
  const m = s.match(/[A-Za-z]\d{3}/);
  return m ? m[0].toUpperCase() : s;
}
// AP 註釋「棟-方位-教室」→ 最後一段
function roomFromNote(note) {
  const parts = String(note || '').split(/[-－]/).map(x => x.trim()).filter(Boolean);
  return parts.length ? parts[parts.length - 1] : '';
}
function sameRoom(a, b) { return !!a && !!b && roomCode(a) === roomCode(b); }

function findHeader_(rows, need) {
  for (let i = 0; i < Math.min(rows.length, 10); i++) {
    const h = rows[i].map(c => String(c).trim());
    if (need.every(n => h.indexOf(n) >= 0)) return { i: i, col: n => h.indexOf(n) };
  }
  return null;
}

// AirWave 匯出檔：用戶端清單 → { kind:'clients', clients:[{ mac, ap, t }] }；AP 清單 → { kind:'aps', aps:[{ ap, note, room }] }；都不是 → null
function parseAirwave(values) {
  const rows = values || [];
  let h = findHeader_(rows, ['MAC 地址', '裝置', '關聯時間']);
  if (h) {
    const out = [];
    rows.slice(h.i + 1).forEach(r => {
      const mac = normMac(r[h.col('MAC 地址')]);
      const ap = String(r[h.col('裝置')] || '').trim();
      if (mac && ap) out.push({ mac: mac, ap: ap, t: parseAwTime(r[h.col('關聯時間')]) });
    });
    return { kind: 'clients', clients: out };
  }
  h = findHeader_(rows, ['裝置', '註釋']);
  if (h) {
    const out = [];
    rows.slice(h.i + 1).forEach(r => {
      const ap = String(r[h.col('裝置')] || '').trim();
      const note = String(r[h.col('註釋')] || '').trim();
      if (ap) out.push({ ap: ap, note: note, room: roomFromNote(note) });
    });
    return { kind: 'aps', aps: out };
  }
  return null;
}

// 一台車的平板 → Wi-Fi 推算教室（多數決）
// devices: [{ name, w:{ ap, t } }]；apRoom: { AP名稱: 教室 }
// 只採用跟這台車最新一筆連線相差 windowHours 內的紀錄（舊的連線不代表現在位置）
function cartWifi(devices, apRoom, home, opt) {
  const o = Object.assign({}, DEFAULT_WIFI, opt || {});
  const pts = (devices || []).filter(d => d.w && d.w.ap);
  if (!pts.length) return { status: 'none', room: '', n: 0, of: 0, at: null, others: [] };
  const latest = Math.max.apply(null, pts.map(d => d.w.t || 0));
  const use = pts.filter(d => !latest || (d.w.t && latest - d.w.t <= o.windowHours * 3600000));
  const cnt = {};
  use.forEach(d => { const r = (apRoom || {})[d.w.ap] || d.w.ap; cnt[r] = (cnt[r] || 0) + 1; });
  const rank = Object.keys(cnt).map(k => ({ room: k, n: cnt[k] })).sort((a, b) => b.n - a.n || a.room.localeCompare(b.room));
  const top = rank[0];
  const h = String(home || '').trim();
  // 連到別間教室的平板（只看採用的紀錄）＝不在車上
  const strays = use.map(d => ({ name: d.name, room: (apRoom || {})[d.w.ap] || d.w.ap }))
    .filter(x => x.room !== top.room && !sameRoom(x.room, top.room))
    .sort((a, b) => a.name.localeCompare(b.name));
  return {
    status: !h ? 'nohome' : sameRoom(h, top.room) ? 'home' : 'away',
    room: top.room, n: top.n, of: use.length, at: latest || null,
    others: rank.slice(1, 4), strays: strays,
  };
}

// ---------- 每日位置紀錄與變動 ----------

const DEFAULT_SNAP = { wifiMaxHours: 36 };

// 一台車一天的位置：Wi-Fi 資料夠新就用 Wi-Fi，否則用經緯度
// p：cartPositions_ 的一列；回傳 { cart, home, where, source, status, strays:[{ name, at }] }
function cartSnapshot(p, now, opt) {
  const o = Object.assign({}, DEFAULT_SNAP, opt || {});
  const w = p.wifi;
  if (w && w.status !== 'none' && w.at && now - w.at <= o.wifiMaxHours * 3600000) {
    return { cart: p.cart, home: p.home || '', where: w.room, source: 'wifi', status: w.status,
      strays: (w.strays || []).map(x => ({ name: x.name, at: x.room })) };
  }
  const where = p.status === 'home' ? p.home : (p.nearest || '');
  return { cart: p.cart, home: p.home || '', where: where, source: (where || (p.away || []).length) ? 'gps' : '',
    status: p.status, strays: (p.away || []).map(x => ({ name: x.name, at: x.m + ' m' })) };
}

// 兩次紀錄比較：prev、cur = [cartSnapshot]
// 回傳 { carts:[{ cart, from, to, home, status }], devices:[{ name, cart, change:'left'|'back', at }] }
function diffSnapshots(prev, cur) {
  const before = {};
  (prev || []).forEach(s => { before[s.cart] = s; });
  const carts = [], devices = [];
  (cur || []).forEach(s => {
    const b = before[s.cart];
    if (!b) return;
    if (s.where && b.where && s.where !== b.where && !sameRoom(s.where, b.where)) {
      carts.push({ cart: s.cart, from: b.where, to: s.where, home: s.home, status: s.status });
    }
    // 經緯度誤差大，平板的離開／回來只在前後兩次都是 Wi-Fi 資料時才比較
    if (s.source !== 'wifi' || b.source !== 'wifi') return;
    const was = {};
    (b.strays || []).forEach(x => { was[x.name] = x; });
    const now = {};
    (s.strays || []).forEach(x => { now[x.name] = x; if (!was[x.name]) devices.push({ name: x.name, cart: s.cart, change: 'left', at: x.at }); });
    (b.strays || []).forEach(x => { if (!now[x.name]) devices.push({ name: x.name, cart: s.cart, change: 'back', at: '' }); });
  });
  return { carts: carts, devices: devices };
}

// 依緊急程度排序：先狀態，再電量由低到高，再名稱
function compareUrgency(a, b) {
  const d = STATUS_ORDER[a.status] - STATUS_ORDER[b.status];
  if (d) return d;
  const ba = a.bat === null || a.bat === undefined ? 999 : a.bat;
  const bb = b.bat === null || b.bat === undefined ? 999 : b.bat;
  if (ba !== bb) return ba - bb;
  return String(a.name).localeCompare(String(b.name));
}

// ---------- Excel 匯出檔 ----------

// values: 二維陣列（第一個含「載具名稱」的列當表頭）；knownLabels: 已知標籤名稱
// 回傳 { devices, error }
function parseExportRows(values, knownLabels) {
  const rows = values || [];
  let hi = -1;
  for (let i = 0; i < Math.min(rows.length, 10); i++) {
    if (rows[i].some(c => String(c).trim() === '載具名稱')) { hi = i; break; }
  }
  if (hi < 0) return { devices: [], error: '找不到「載具名稱」欄，請確認是 SudoMDM「匯出至 Excel」的檔案' };
  const head = rows[hi].map(c => String(c).trim());
  const col = n => head.indexOf(n);
  const c = { name: col('載具名稱'), bat: col('電池'), last: col('最後上線時間'), labels: col('標籤'), os: col('操作系統'), model: col('產品名稱') };
  if (c.bat < 0 || c.last < 0) return { devices: [], error: '匯出時請勾選「電池」與「最後上線時間」欄位' };
  const known = (knownLabels || []).map(s => String(s).trim()).filter(Boolean)
    .sort((a, b) => b.length - a.length);
  const devices = [];
  for (let i = hi + 1; i < rows.length; i++) {
    const r = rows[i];
    const name = String(r[c.name] || '').trim();
    if (!name) continue;
    const labelText = c.labels >= 0 ? String(r[c.labels] || '') : '';
    const lower = labelText.toLowerCase();
    const labels = known.filter(k => lower.indexOf(k.toLowerCase()) >= 0);
    devices.push({
      name: name,
      labels: labels,
      bat: r[c.bat],
      last: r[c.last],
      os: c.os >= 0 ? String(r[c.os] || '') : '',
      model: c.model >= 0 ? String(r[c.model] || '') : '',
      teacher: false,
    });
  }
  return { devices: devices, error: devices.length ? '' : '檔案裡沒有任何平板資料' };
}

// Node 測試用
if (typeof module !== 'undefined') {
  module.exports = { DEFAULT_RULES, STATUS_LABEL, toMs, fmtTime, localMinuteOfDay, inWindow, parseBattery, addPoint,
    evaluate, needsCheck, isAlert, assignCart, normalizeIncoming, mergeDevices, compareUrgency, parseExportRows,
    parseLatLng, distM, cartPosition, locateCart, DEFAULT_GEO,
    normMac, parseAwTime, roomCode, roomFromNote, sameRoom, parseAirwave, cartWifi, DEFAULT_WIFI,
    cartSnapshot, diffSnapshots, DEFAULT_SNAP };
}
