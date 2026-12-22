/**
 * 手机 App 云端设备登记与远程锁定模块（对接 Cloudflare Workers 授权中心）
 */
(function (global) {
  'use strict';

  const CLOUD_AUTH_URL = 'https://air-auth.lee1243821364.workers.dev';
  const APP_VERSION = '1.1.0';
  const CHECK_INTERVAL_MS = 5 * 60 * 1000;

  let cachedDid = null;
  let lastState = null;

  function genHex16() {
    if (global.crypto && typeof global.crypto.getRandomValues === 'function') {
      const arr = new Uint8Array(8);
      global.crypto.getRandomValues(arr);
      return Array.from(arr).map(b => b.toString(16).padStart(2, '0')).join('');
    }
    let out = '';
    for (let i = 0; i < 16; i++) out += Math.floor(Math.random() * 16).toString(16);
    return out;
  }

  async function getOrCreateDid() {
    if (cachedDid) return cachedDid;
    const re = /^[0-9a-f]{16}$/;
    try {
      const saved = await global.AirStorage.getJson('auth/device_id');
      if (saved && typeof saved.did === 'string' && re.test(saved.did)) {
        cachedDid = saved.did;
        return cachedDid;
      }
    } catch (_e) { /* ignore */ }
    try {
      const ls = global.localStorage.getItem('air_app_did');
      if (ls && re.test(ls)) {
        cachedDid = ls;
        await global.AirStorage.setJson('auth/device_id', { did: cachedDid });
        return cachedDid;
      }
    } catch (_e) { /* ignore */ }

    cachedDid = genHex16();
    try { global.localStorage.setItem('air_app_did', cachedDid); } catch (_e) { /* ignore */ }
    try { await global.AirStorage.setJson('auth/device_id', { did: cachedDid }); } catch (_e) { /* ignore */ }
    return cachedDid;
  }

  function detectDeviceLabel() {
    const ua = String((global.navigator && global.navigator.userAgent) || '');
    const ual = ua.toLowerCase();
    const isNat = global.AirStorage && global.AirStorage.isNative();
    let plat = '未知设备';
    if (ual.includes('iphone')) plat = 'iPhone';
    else if (ual.includes('ipad')) plat = 'iPad';
    else if (ual.includes('harmonyos')) plat = '鸿蒙手机';
    else if (ual.includes('android')) plat = 'Android手机';
    else if (ual.includes('macintosh')) plat = 'Mac';
    else if (ual.includes('windows')) plat = 'Windows';
    return `${plat} · ${isNat ? '独立App' : '浏览器预览'}`;
  }

  async function postCheck(payload) {
    const url = `${CLOUD_AUTH_URL}/api/app/check`;
    const capHttp = global.Capacitor && global.Capacitor.Plugins && global.Capacitor.Plugins.CapacitorHttp;
    if (global.AirStorage && global.AirStorage.isNative() && capHttp) {
      const resp = await capHttp.request({
        url,
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        data: payload,
        connectTimeout: 8000,
        readTimeout: 8000,
      });
      if (resp.status < 200 || resp.status >= 300) throw new Error(`HTTP ${resp.status}`);
      return typeof resp.data === 'string' ? JSON.parse(resp.data) : resp.data;
    }

    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 8000);
    try {
      const r = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
        signal: ctrl.signal,
      });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || `HTTP ${r.status}`);
      return j;
    } finally {
      clearTimeout(timer);
    }
  }

  function ensureOverlay() {
    let el = document.getElementById('cloud-lock-overlay');
    if (el) return el;
    el = document.createElement('div');
    el.id = 'cloud-lock-overlay';
    el.className = 'cloud-lock-overlay';
    el.style.display = 'none';
    document.body.appendChild(el);
    return el;
  }

  function showLockOverlay(info) {
    const el = ensureOverlay();
    const isBanned = info.status === 'banned';
    const title = isBanned ? '访问已被禁止' : '设备未获授权';
    const desc = info.reason || '当前已开启设备锁定模式，请将下方设备识别码发给管理员放行。';
    const code = info.code || 'DEV-UNKNOWN';
    const label = info.device_label || detectDeviceLabel();
    el.innerHTML = `
      <div class="cloud-lock-box">
        <div class="cloud-lock-icon">${isBanned ? '⛔' : '🔒'}</div>
        <h2>${title}</h2>
        <p>${desc}</p>
        <div class="cloud-lock-info">
          <div><span>设备识别码</span><strong class="cloud-code-pill">${code}</strong></div>
          <div><span>当前设备</span><strong>${label}</strong></div>
        </div>
        <div class="cloud-lock-btns">
          <button class="btn" id="btn-cloud-recheck" onclick="window.AirCloudAuth.recheck()">已放行？重新检查权限</button>
          <button class="btn sec" onclick="window.AirCloudAuth.copyCode('${code}')">复制设备识别码</button>
        </div>
        <div class="cloud-lock-tip" id="cloud-lock-tip"></div>
      </div>
    `;
    el.style.display = 'flex';
  }

  function hideLockOverlay() {
    const el = document.getElementById('cloud-lock-overlay');
    if (el) el.style.display = 'none';
  }

  async function saveLastDecision(obj) {
    lastState = obj;
    try { await global.AirStorage.setJson('auth/last_decision', obj); } catch (_e) { /* ignore */ }
  }

  async function loadLastDecision() {
    if (lastState) return lastState;
    try {
      const saved = await global.AirStorage.getJson('auth/last_decision');
      if (saved) { lastState = saved; return saved; }
    } catch (_e) { /* ignore */ }
    return null;
  }

  async function checkCloudAuth(isLaunch = false) {
    const did = await getOrCreateDid();
    const deviceLabel = detectDeviceLabel();
    const code = `DEV-${did.slice(0, 6).toUpperCase()}`;

    try {
      const res = await postCheck({
        did,
        device_label: deviceLabel,
        app_version: APP_VERSION,
        is_launch: isLaunch,
      });
      if (res && res.ok) {
        const decision = {
          blocked: !!res.blocked,
          status: res.status || 'pending',
          code: res.code || code,
          reason: res.reason || '',
          device_label: deviceLabel,
          updated_at: Date.now(),
        };
        await saveLastDecision(decision);
        if (decision.blocked) showLockOverlay(decision);
        else hideLockOverlay();
        return decision;
      }
    } catch (_e) {
      // 网络暂不可达时：若上次已被锁/拉黑则继续拦截；否则放行，避免断网锁死自己手机
      const prev = await loadLastDecision();
      if (prev && prev.blocked) {
        showLockOverlay({
          ...prev,
          reason: (prev.reason || '当前设备未获授权') + '（当前无法连接云端授权服务，请联网后重试）',
        });
        return prev;
      }
    }
    return { blocked: false, code, device_label: deviceLabel };
  }

  async function recheck() {
    const btn = document.getElementById('btn-cloud-recheck');
    const tip = document.getElementById('cloud-lock-tip');
    if (btn) btn.disabled = true;
    if (tip) tip.textContent = '正在向云端授权中心核验权限...';
    const res = await checkCloudAuth(false);
    if (btn) btn.disabled = false;
    if (tip && res && res.blocked) {
      tip.textContent = '暂未放行，请确认管理员已在后台点击「放行」后再试。';
    }
  }

  function copyCode(code) {
    const tip = document.getElementById('cloud-lock-tip');
    if (global.navigator && global.navigator.clipboard && global.navigator.clipboard.writeText) {
      global.navigator.clipboard.writeText(code).then(() => {
        if (tip) tip.textContent = `已复制设备码：${code}`;
      }).catch(() => {
        if (tip) tip.textContent = `设备码：${code}（请手动截图或抄写发给管理员）`;
      });
    } else if (tip) {
      tip.textContent = `设备码：${code}`;
    }
  }

  function initCloudAuth() {
    // 若本地记录上次已被拉黑/锁定，启动瞬间先展示拦截页避免闪现数据，同时后台核验最新状态
    loadLastDecision().then(prev => {
      if (prev && prev.blocked) showLockOverlay(prev);
      checkCloudAuth(true);
    });
    setInterval(() => { checkCloudAuth(false); }, CHECK_INTERVAL_MS);
  }

  global.AirCloudAuth = {
    CLOUD_AUTH_URL,
    getOrCreateDid,
    checkCloudAuth,
    recheck,
    copyCode,
    initCloudAuth,
  };

  document.addEventListener('DOMContentLoaded', () => {
    initCloudAuth();
  });
})(window);
