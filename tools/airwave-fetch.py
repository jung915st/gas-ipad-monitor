#!/usr/bin/env python3
"""AirWave → GAS：查每台平板最近連線的 AP，送到 iPad 電量監控站（只用 Python 標準函式庫）。

在 obsv01 執行（校內網路才連得到 AirWave）：
  python3 tools/airwave-fetch.py --google-login   第一次：用學校帳號授權（儀表板限網域登入，送資料要帶 Google 權杖）
  python3 tools/airwave-fetch.py --probe [MAC]    只登入 AirWave，列出回應的欄位結構（不碰 GAS，檢查用）
  python3 tools/airwave-fetch.py --dry-run   全部跑一次但不送到 GAS，只印統計
  python3 tools/airwave-fetch.py             正式執行（cron 每天跑）

設定檔（預設在 repo 根目錄 .airwave.env，不進 git，權限 600）：
  AIRWAVE_URL=https://aw1.example.edu.tw/
  AIRWAVE_USER=...
  AIRWAVE_PASS=...
  AIRWAVE_INSECURE=1        AirWave 憑證鏈不完整時設 1（只對 AirWave 關閉驗證，送 GAS 仍驗證）
  GAS_URL=https://script.google.com/a/<網域>/macros/s/<部署ID>/exec
  GAS_TOKEN=...             試算表「設定」的收集密鑰
  GOOGLE_CLIENT_SECRET=     （選填）OAuth 桌面用戶端 JSON，預設 ~/.clasp-home/client_secret.json
  GOOGLE_TOKEN_FILE=        （選填）授權後的權杖檔，預設 ~/.airwave-google-token.json
"""
import http.cookiejar
import json
import os
import ssl
import sys
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime, timezone

HERE = os.path.dirname(os.path.abspath(__file__))
ENV_FILE = os.environ.get('AIRWAVE_ENV', os.path.join(HERE, '..', '.airwave.env'))


def load_env(path):
    cfg = {}
    with open(path, encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith('#') or '=' not in line:
                continue
            k, v = line.split('=', 1)
            cfg[k.strip()] = v.strip().strip('"').strip("'")
    cfg.setdefault('GOOGLE_CLIENT_SECRET', os.path.expanduser('~/.clasp-home/client_secret.json'))
    cfg.setdefault('GOOGLE_TOKEN_FILE', os.path.expanduser('~/.airwave-google-token.json'))
    return cfg


def need(cfg, *keys):
    for k in keys:
        if not cfg.get(k):
            sys.exit('設定檔缺少 ' + k + '：' + ENV_FILE)


# ---------- Google 授權：儀表板網頁應用程式限學校網域，伺服器呼叫要帶使用者的 OAuth 權杖 ----------
GOOGLE_SCOPE = 'https://www.googleapis.com/auth/drive.readonly'  # Apps Script 網頁應用程式接受帶 Drive 權限的權杖
REDIRECT = 'http://localhost:8765/'


def client_secret(cfg):
    with open(cfg['GOOGLE_CLIENT_SECRET'], encoding='utf-8') as f:
        j = json.load(f)
    j = j.get('installed') or j.get('web') or j
    return j['client_id'], j['client_secret']


def post_form(url, fields):
    data = urllib.parse.urlencode(fields).encode()
    with urllib.request.urlopen(urllib.request.Request(url, data=data), timeout=30) as r:
        return json.loads(r.read().decode('utf-8'))


def google_login(cfg):
    cid, csec = client_secret(cfg)
    url = 'https://accounts.google.com/o/oauth2/v2/auth?' + urllib.parse.urlencode({
        'client_id': cid, 'redirect_uri': REDIRECT, 'response_type': 'code', 'scope': GOOGLE_SCOPE,
        'access_type': 'offline', 'prompt': 'consent'})
    print('1. 用瀏覽器打開下面網址，以學校帳號（部署儀表板的那個帳號）登入並允許：\n\n' + url + '\n')
    print('2. 允許後瀏覽器會跳到 localhost 並顯示「無法連線」，這是正常的。')
    pasted = input('3. 把那一頁網址列的完整網址貼在這裡，按 Enter：').strip()
    qs = urllib.parse.parse_qs(urllib.parse.urlparse(pasted).query)
    code = (qs.get('code') or [pasted])[0]
    tok = post_form('https://oauth2.googleapis.com/token', {
        'code': code, 'client_id': cid, 'client_secret': csec, 'redirect_uri': REDIRECT, 'grant_type': 'authorization_code'})
    if not tok.get('refresh_token'):
        sys.exit('沒有拿到 refresh token：' + json.dumps({k: v for k, v in tok.items() if 'token' not in k}))
    path = cfg['GOOGLE_TOKEN_FILE']
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, 'w') as f:
        json.dump({'refresh_token': tok['refresh_token']}, f)
    print('已存到 ' + path + '（權限 600）')


def google_access_token(cfg):
    path = cfg['GOOGLE_TOKEN_FILE']
    if not os.path.exists(path):
        sys.exit('還沒授權：請先執行 python3 tools/airwave-fetch.py --google-login')
    with open(path, encoding='utf-8') as f:
        rt = json.load(f)['refresh_token']
    cid, csec = client_secret(cfg)
    tok = post_form('https://oauth2.googleapis.com/token', {
        'refresh_token': rt, 'client_id': cid, 'client_secret': csec, 'grant_type': 'refresh_token'})
    if 'access_token' not in tok:
        sys.exit('Google 授權失效，請重新執行 --google-login')
    return tok['access_token']


def local(tag):
    return tag.rsplit('}', 1)[-1] if isinstance(tag, str) else ''


def norm_mac(v):
    h = ''.join(c for c in str(v or '').lower() if c in '0123456789abcdef')
    return h if len(h) == 12 else ''


def colon_mac(h):
    return ':'.join(h[i:i + 2] for i in range(0, 12, 2)).upper()


def to_ms(v):
    """AirWave 時間：epoch 秒、epoch 毫秒或 ISO 字串 → ms；看不懂回 None。"""
    s = str(v or '').strip()
    if not s:
        return None
    if s.isdigit():
        n = int(s)
        return n if n > 10 ** 12 else n * 1000
    for fmt in ('%Y-%m-%dT%H:%M:%S%z', '%Y-%m-%dT%H:%M:%S.%f%z', '%Y-%m-%d %H:%M:%S %z', '%Y-%m-%dT%H:%M:%SZ'):
        try:
            d = datetime.strptime(s.replace('Z', '+0000') if fmt.endswith('%z') else s, fmt)
            if d.tzinfo is None:
                d = d.replace(tzinfo=timezone.utc)
            return int(d.timestamp() * 1000)
        except ValueError:
            pass
    return None


class AirWave:
    def __init__(self, cfg):
        self.base = cfg['AIRWAVE_URL'].rstrip('/') + '/'
        ctx = ssl.create_default_context()
        if cfg.get('AIRWAVE_CAFILE'):
            ctx.load_verify_locations(cfg['AIRWAVE_CAFILE'])
        elif cfg.get('AIRWAVE_INSECURE') == '1':
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
        self.jar = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPSHandler(context=ctx), urllib.request.HTTPCookieProcessor(self.jar))
        self.user, self.pw = cfg['AIRWAVE_USER'], cfg['AIRWAVE_PASS']

    def login(self):
        data = urllib.parse.urlencode({'credential_0': self.user, 'credential_1': self.pw, 'destination': '/', 'login': 'Log In'}).encode()
        r = self.opener.open(urllib.request.Request(self.base + 'LOGIN', data=data), timeout=30)
        r.read()
        if not any(True for _ in self.jar):
            sys.exit('AirWave 登入失敗（沒有拿到 session cookie），請檢查帳號密碼')

    def xml(self, path, params=None):
        url = self.base + path + ('?' + urllib.parse.urlencode(params) if params else '')
        body = self.opener.open(url, timeout=60).read()
        if body.lstrip()[:1] != b'<' or b'<html' in body[:200].lower():
            raise RuntimeError(path + ' 回傳的不是 XML（可能沒登入或沒有 API 權限）')
        return ET.fromstring(body)


def ap_names(root):
    """ap_list.xml → {AP id: AP 名稱}"""
    out = {}
    for el in root.iter():
        if local(el.tag) == 'ap' and el.get('id'):
            name = next((c.text for c in el if local(c.tag) == 'name' and c.text), None)
            if name:
                out[el.get('id')] = name.strip()
    return out


def latest_association(root, names):
    """client_detail.xml → (AP 名稱, 連線時間 ms)。取 connect_time 最新的那筆 association。"""
    best = None
    for assoc in (el for el in root.iter() if local(el.tag) == 'association'):
        ap, t = None, None
        for c in assoc.iter():
            tag = local(c.tag)
            if tag == 'ap' and ap is None:
                ap = names.get(c.get('id') or '') or (c.text or '').strip() or c.get('id')
            elif tag in ('connect_time', 'connected_time', 'start_time') and t is None:
                t = to_ms(c.text)
        if ap and (best is None or (t or 0) > (best[1] or 0)):
            best = (ap, t)
    return best


def gas_post(cfg, body, access_token):
    data = json.dumps(dict(body, token=cfg['GAS_TOKEN'])).encode()
    req = urllib.request.Request(cfg['GAS_URL'], data=data, headers={
        'Content-Type': 'text/plain;charset=utf-8', 'Authorization': 'Bearer ' + access_token})
    with urllib.request.urlopen(req, timeout=120) as r:  # Apps Script 302 轉址到結果頁，urllib 會自動跟
        return json.loads(r.read().decode('utf-8'))


def outline(el, depth=0, seen=None, out=None):
    """只列出元素名稱與屬性名稱（不印值），檢查 XML 結構用。"""
    seen = seen if seen is not None else set()
    out = out if out is not None else []
    key = (depth, local(el.tag))
    if key not in seen and depth < 6:
        seen.add(key)
        out.append('  ' * depth + local(el.tag) + (' [' + ','.join(sorted(el.attrib)) + ']' if el.attrib else ''))
        for c in el:
            outline(c, depth + 1, seen, out)
    return out


def main():
    mode = sys.argv[1] if len(sys.argv) > 1 else ''
    cfg = load_env(ENV_FILE)
    if mode == '--google-login':
        return google_login(cfg)
    need(cfg, 'AIRWAVE_URL', 'AIRWAVE_USER', 'AIRWAVE_PASS')
    if mode == '--probe':  # 只測 AirWave
        aw = AirWave(cfg)
        aw.login()
        root = aw.xml('ap_list.xml')
        print('AirWave 登入成功，AP %d 台' % len(ap_names(root)))
        print('ap_list.xml 結構：\n' + '\n'.join(outline(root)))
        mac = norm_mac(sys.argv[2]) if len(sys.argv) > 2 else ''
        if mac:
            cd = aw.xml('client_detail.xml', {'mac': colon_mac(mac)})
            print('client_detail.xml 結構：\n' + '\n'.join(outline(cd)))
            print('最近連線：' + repr(latest_association(cd, ap_names(root))))
        return
    need(cfg, 'GAS_URL', 'GAS_TOKEN')
    started = time.time()
    token = google_access_token(cfg)
    macs = gas_post(cfg, {'type': 'airwave-macs'}, token)
    if not macs.get('ok'):
        sys.exit('GAS 拒絕：' + str(macs.get('error')))
    macs = [m for m in (norm_mac(x) for x in macs['macs']) if m]
    aw = AirWave(cfg)
    aw.login()
    names = ap_names(aw.xml('ap_list.xml'))
    print('平板 %d 台、AirWave AP %d 台' % (len(macs), len(names)))
    clients, miss, err = [], 0, 0
    for m in macs:
        try:
            a = latest_association(aw.xml('client_detail.xml', {'mac': colon_mac(m)}), names)
        except Exception as e:  # 單台失敗不影響其他台
            err += 1
            if err <= 3:
                print('查詢失敗 %s：%s' % (colon_mac(m), e), file=sys.stderr)
            continue
        if a:
            clients.append({'mac': m, 'ap': a[0], 't': a[1]})
        else:
            miss += 1
    print('有連線紀錄 %d 台、沒有紀錄 %d 台、查詢失敗 %d 台（%.0f 秒）' % (len(clients), miss, err, time.time() - started))
    if mode == '--dry-run' or not clients:
        return
    r = gas_post(cfg, {'type': 'airwave', 'clients': clients}, token)
    print('GAS：' + json.dumps(r, ensure_ascii=False))
    if not r.get('ok'):
        sys.exit(1)


if __name__ == '__main__':
    main()
