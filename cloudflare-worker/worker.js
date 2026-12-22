/**
 * 开封空气统计 App —— Cloudflare Workers + KV 免费云端授权中心
 * 绑定要求：在 Worker 设置 -> 绑定 中添加 KV 命名空间，变量名必须为 AIR_KV
 * 管理后台地址：https://<你的worker域名>/stats （初始管理口令：123456）
 */

const DEFAULT_ADMIN_KEY = '123456';
const ONLINE_WINDOW_MS = 5 * 60 * 1000;
const WRITE_THROTTLE_MS = 180 * 1000; // 同设备无状态变化时 3 分钟写一次 KV，远低于免费版每日 1000 次写入上限
const DID_RE = /^[0-9a-f]{16}$/;

const CORS_HEADERS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type',
};

function nowBeijingParts(nowMs = Date.now()) {
  const d = new Date(nowMs + 8 * 3600 * 1000);
  const pad = (n) => String(n).padStart(2, '0');
  const ymd = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  const full = `${ymd} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
  return { ymd, full };
}

async function sha256Hex(text) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(String(text)));
  return Array.from(new Uint8Array(buf)).map(b => b.toString(16).padStart(2, '0')).join('');
}

async function adminToken(adminKey) {
  return sha256Hex('kaifeng-cf-guard-v1:' + String(adminKey));
}

function parseCookies(req) {
  const out = {};
  const raw = req.headers.get('Cookie') || '';
  for (const part of raw.split(';')) {
    const idx = part.indexOf('=');
    if (idx > 0) {
      const k = part.slice(0, idx).trim();
      const v = part.slice(idx + 1).trim();
      if (k) out[k] = v;
    }
  }
  return out;
}

function defaultState() {
  return { admin_key: DEFAULT_ADMIN_KEY, lock_enabled: false, devices: {} };
}

async function loadState(env) {
  if (!env || !env.AIR_KV) {
    throw new Error('未绑定 KV 命名空间 AIR_KV，请在 Worker 设置 -> 绑定 中添加变量名 AIR_KV');
  }
  const raw = await env.AIR_KV.get('state', 'json');
  if (!raw || typeof raw !== 'object') return defaultState();
  const key = String(raw.admin_key || '').trim();
  return {
    admin_key: key.length >= 4 ? key : DEFAULT_ADMIN_KEY,
    lock_enabled: !!raw.lock_enabled,
    devices: (raw.devices && typeof raw.devices === 'object') ? raw.devices : {},
  };
}

async function saveState(env, state) {
  await env.AIR_KV.put('state', JSON.stringify(state));
}

function jsonResp(obj, status = 200, extraHeaders = {}) {
  return new Response(JSON.stringify(obj), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
      ...CORS_HEADERS,
      ...extraHeaders,
    },
  });
}

function htmlResp(html, status = 200, extraHeaders = {}) {
  return new Response(html, {
    status,
    headers: {
      'Content-Type': 'text/html; charset=utf-8',
      'Cache-Control': 'no-store',
      ...extraHeaders,
    },
  });
}

function buildStatsPayload(state) {
  const nowMs = Date.now();
  const { ymd, full } = nowBeijingParts(nowMs);
  const list = [];
  let online = 0, today = 0, approved = 0;

  for (const [did, raw] of Object.entries(state.devices || {})) {
    if (!raw || typeof raw !== 'object') continue;
    const lastTs = Number(raw.last_ts || 0);
    const isOnline = (nowMs - lastTs) <= ONLINE_WINDOW_MS;
    const isToday = raw.today_date === ymd || String(raw.last_seen || '').slice(0, 10) === ymd;
    const status = ['approved', 'pending', 'banned'].includes(raw.status) ? raw.status : 'pending';
    if (isOnline) online++;
    if (isToday) today++;
    if (status === 'approved') approved++;

    list.push({
      did,
      code: raw.code || `DEV-${did.slice(0, 6).toUpperCase()}`,
      note: raw.note || '',
      status,
      device_label: raw.device_label || '未知设备',
      ip: raw.ip || '',
      app_version: raw.app_version || '',
      first_seen: raw.first_seen || '',
      last_seen: raw.last_seen || '',
      last_ts: lastTs,
      hits: Number(raw.hits || 0),
      today_hits: raw.today_date === ymd ? Number(raw.today_hits || 0) : 0,
      is_online: isOnline,
      is_today: isToday,
    });
  }

  list.sort((a, b) => (a.is_online === b.is_online ? b.last_ts - a.last_ts : (a.is_online ? -1 : 1)));
  return {
    ok: true,
    lock_enabled: state.lock_enabled,
    is_default_key: state.admin_key === DEFAULT_ADMIN_KEY,
    summary: { online, today, total: list.length, approved },
    devices: list,
    server_time: full,
  };
}

export default {
  async fetch(request, env) {
    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers: CORS_HEADERS });
    }

    const url = new URL(request.url);
    const path = url.pathname;

    try {
      // 1. 手机 App 启动/心跳鉴权接口
      if (path === '/api/app/check' && request.method === 'POST') {
        let body = {};
        try { body = await request.json(); } catch (_e) { body = {}; }
        const did = String(body.did || '').trim().toLowerCase();
        if (!DID_RE.test(did)) {
          return jsonResp({ error: '无效的设备标识' }, 400);
        }
        const deviceLabel = String(body.device_label || body.platform || '手机App').slice(0, 60);
        const appVersion = String(body.app_version || '').slice(0, 20);
        const isLaunch = body.is_launch !== false;
        const ip = request.headers.get('CF-Connecting-IP') || '';

        const state = await loadState(env);
        const nowMs = Date.now();
        const { ymd, full } = nowBeijingParts(nowMs);
        let dev = state.devices[did];
        let needWrite = false;

        if (!dev || typeof dev !== 'object') {
          dev = {
            did,
            code: `DEV-${did.slice(0, 6).toUpperCase()}`,
            note: '',
            status: 'pending',
            device_label: deviceLabel,
            ip,
            app_version: appVersion,
            first_seen: full,
            last_seen: full,
            last_ts: nowMs,
            hits: 1,
            today_date: ymd,
            today_hits: 1,
          };
          state.devices[did] = dev;
          needWrite = true;
        } else {
          const prevTs = Number(dev.last_ts || 0);
          const dateChanged = dev.today_date !== ymd;
          const ipChanged = ip && ip !== dev.ip;
          const labelChanged = deviceLabel && deviceLabel !== dev.device_label;
          if (isLaunch || dateChanged || ipChanged || labelChanged || (nowMs - prevTs) >= WRITE_THROTTLE_MS) {
            if (dateChanged) {
              dev.today_date = ymd;
              dev.today_hits = 0;
            }
            if (isLaunch) {
              dev.hits = Number(dev.hits || 0) + 1;
              dev.today_hits = Number(dev.today_hits || 0) + 1;
            }
            if (ip) dev.ip = ip;
            if (deviceLabel) dev.device_label = deviceLabel;
            if (appVersion) dev.app_version = appVersion;
            dev.last_seen = full;
            dev.last_ts = nowMs;
            needWrite = true;
          }
        }

        if (needWrite) await saveState(env, state);

        const status = dev.status || 'pending';
        const blocked = status === 'banned' || (state.lock_enabled && status !== 'approved');
        const reason = status === 'banned'
          ? '该设备已被管理员禁止访问'
          : (blocked ? `已开启设备锁定，请将设备码 ${dev.code} 发给管理员放行` : '');

        return jsonResp({
          ok: true,
          allowed: !blocked,
          blocked,
          status,
          code: dev.code,
          lock_enabled: state.lock_enabled,
          reason,
        });
      }

      // 2. 隐藏后台页面 (/ 或 /stats)
      if (path === '/' || path === '/stats') {
        const state = await loadState(env);
        const keyParam = (url.searchParams.get('key') || '').trim();
        if (keyParam) {
          if (keyParam === state.admin_key) {
            const tok = await adminToken(state.admin_key);
            return new Response(null, {
              status: 302,
              headers: {
                Location: '/stats',
                'Set-Cookie': `air_admin=${tok}; Max-Age=2592000; Path=/; HttpOnly; Secure; SameSite=Lax`,
              },
            });
          }
          return htmlResp(renderLoginHtml('管理口令错误，请重试'));
        }
        const cookies = parseCookies(request);
        const expected = await adminToken(state.admin_key);
        if (cookies.air_admin !== expected) {
          return htmlResp(renderLoginHtml(''));
        }
        return htmlResp(renderStatsHtml());
      }

      // 3. 登录 / 退出
      if (path === '/api/stats/login' && request.method === 'POST') {
        const body = await request.json().catch(() => ({}));
        const keyIn = String(body.key || '').trim();
        const state = await loadState(env);
        if (!keyIn || keyIn !== state.admin_key) {
          return jsonResp({ error: '管理口令错误' }, 403);
        }
        const tok = await adminToken(state.admin_key);
        return jsonResp({ ok: true }, 200, {
          'Set-Cookie': `air_admin=${tok}; Max-Age=2592000; Path=/; HttpOnly; Secure; SameSite=Lax`,
        });
      }

      if (path === '/api/stats/logout' && request.method === 'POST') {
        return jsonResp({ ok: true }, 200, {
          'Set-Cookie': 'air_admin=; Max-Age=0; Path=/; HttpOnly; Secure; SameSite=Lax',
        });
      }

      // 4. 需鉴权的后台接口
      if (path.startsWith('/api/stats/')) {
        const state = await loadState(env);
        const cookies = parseCookies(request);
        const expected = await adminToken(state.admin_key);
        if (cookies.air_admin !== expected) {
          return jsonResp({ error: '未登录或会话已失效' }, 401);
        }

        if (path === '/api/stats/data' && request.method === 'GET') {
          return jsonResp(buildStatsPayload(state));
        }

        if (path === '/api/stats/toggle_lock' && request.method === 'POST') {
          const body = await request.json().catch(() => ({}));
          state.lock_enabled = 'lock_enabled' in body ? !!body.lock_enabled : !state.lock_enabled;
          await saveState(env, state);
          return jsonResp(buildStatsPayload(state));
        }

        if (path === '/api/stats/device_action' && request.method === 'POST') {
          const body = await request.json().catch(() => ({}));
          const did = String(body.did || '').trim();
          const action = String(body.action || '').trim();
          const note = String(body.note || '').trim().slice(0, 40);
          if (!state.devices[did]) return jsonResp({ error: '设备不存在' }, 404);
          if (action === 'approve') state.devices[did].status = 'approved';
          else if (action === 'revoke') state.devices[did].status = 'pending';
          else if (action === 'ban') state.devices[did].status = 'banned';
          else if (action === 'rename') state.devices[did].note = note;
          else if (action === 'delete') delete state.devices[did];
          else return jsonResp({ error: '不支持的操作' }, 400);
          await saveState(env, state);
          return jsonResp(buildStatsPayload(state));
        }

        if (path === '/api/stats/change_key' && request.method === 'POST') {
          const body = await request.json().catch(() => ({}));
          const newKey = String(body.new_key || '').trim();
          if (newKey.length < 4 || newKey.length > 32) {
            return jsonResp({ error: '新口令长度需在 4~32 位之间' }, 400);
          }
          state.admin_key = newKey;
          await saveState(env, state);
          const tok = await adminToken(newKey);
          return jsonResp({ ok: true }, 200, {
            'Set-Cookie': `air_admin=${tok}; Max-Age=2592000; Path=/; HttpOnly; Secure; SameSite=Lax`,
          });
        }
      }

      return jsonResp({ error: 'Not Found' }, 404);
    } catch (err) {
      return jsonResp({ error: String(err && err.message ? err.message : err) }, 500);
    }
  },
};

function renderLoginHtml(err) {
  const errBox = err ? `<div class="err">${err}</div>` : '';
  return `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>App 设备授权中心登录</title>
<style>*{box-sizing:border-box}body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:18px;background:linear-gradient(160deg,#0f172a 0%,#1e3a8a 100%);font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif}
.card{width:100%;max-width:380px;background:#fff;border-radius:16px;padding:26px 22px;box-shadow:0 16px 36px rgba(0,0,0,.25)}
h1{margin:0 0 6px;font-size:18px;color:#0f172a}.sub{margin:0 0 18px;font-size:12.5px;color:#64748b}
input{width:100%;padding:11px 12px;border:1px solid #cbd5e1;border-radius:10px;font-size:15px;margin-bottom:12px}
button{width:100%;padding:11px;border:none;border-radius:10px;background:#2563eb;color:#fff;font-size:14.5px;font-weight:700;cursor:pointer}
.err{background:#fee2e2;color:#b91c1c;border:1px solid #fecaca;padding:8px 10px;border-radius:8px;font-size:12.5px;margin-bottom:12px}</style></head>
<body><div class="card"><h1>开封空气统计 App 授权中心</h1><div class="sub">Cloudflare 云端设备管理后台</div><div id="msg">${errBox}</div>
<form onsubmit="return doLogin(event)"><input type="password" id="key" placeholder="输入管理口令（初始：123456）" autofocus><button type="submit" id="btn">登录管理后台</button></form></div>
<script>function doLogin(e){e.preventDefault();const key=document.getElementById('key').value.trim();if(!key)return false;document.getElementById('btn').disabled=true;
fetch('/api/stats/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({key})}).then(r=>r.json().then(d=>({ok:r.ok,d}))).then(res=>{if(res.ok&&res.d.ok)location.href='/stats';else{document.getElementById('msg').innerHTML='<div class="err">'+(res.d.error||'登录失败')+'</div>';document.getElementById('btn').disabled=false;}});return false;}</script></body></html>`;
}

function renderStatsHtml() {
  return `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>App 云端设备管理后台</title>
<style>:root{--bg:#f1f5f9;--card:#fff;--border:#e2e8f0;--navy:#0f172a;--blue:#2563eb;--green:#16a34a;--red:#dc2626;--amber:#d97706;--muted:#64748b}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--navy);font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;padding-bottom:36px}
header{background:linear-gradient(135deg,#0f172a 0%,#1e40af 100%);color:#fff;padding:16px 18px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px}
header h1{margin:0;font-size:17px}header .sub{font-size:12px;opacity:.85;margin-top:2px}
.h-btn{background:rgba(255,255,255,.15);color:#fff;border:1px solid rgba(255,255,255,.25);border-radius:8px;padding:6px 12px;font-size:12.5px;font-weight:600;cursor:pointer}
.wrap{max-width:1050px;margin:0 auto;padding:16px 14px}
.warn{background:#fef3c7;border:1px solid #fcd34d;color:#92400e;border-radius:10px;padding:10px 14px;font-size:13px;margin-bottom:14px;display:none}
.grid4{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:14px}
.kpi{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:14px}.kpi .k{font-size:12px;color:var(--muted)}.kpi .v{font-size:26px;font-weight:800;margin-top:4px}.kpi.online .v{color:var(--green)}
.card{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:16px;margin-bottom:14px;box-shadow:0 2px 8px rgba(15,23,42,.04)}
.row{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
.pill{display:inline-block;padding:2px 9px;border-radius:999px;font-size:11.5px;font-weight:700}
.pill-open{background:#dcfce7;color:#15803d}.pill-lock{background:#fee2e2;color:#b91c1c}.pill-online{background:#dcfce7;color:#15803d}
.pill-approved{background:#dbeafe;color:#1d4ed8}.pill-pending{background:#fef3c7;color:#b45309}.pill-banned{background:#fee2e2;color:#b91c1c}
.btn{border:none;border-radius:8px;padding:8px 14px;font-size:13px;font-weight:700;cursor:pointer;color:#fff;background:var(--blue)}
.btn.green{background:var(--green)}.btn.red{background:var(--red)}.btn.amber{background:var(--amber)}.btn.sec{background:#475569}.btn.sm{padding:5px 10px;font-size:12px;border-radius:6px}
.dev-list{display:flex;flex-direction:column;gap:10px}.dev-item{border:1px solid var(--border);border-radius:12px;padding:12px 14px;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
.dev-code{font-family:ui-monospace,monospace;font-weight:800;font-size:13.5px}.dev-note{font-weight:700;color:#1e40af;font-size:13.5px}
.dev-meta{font-size:12px;color:#475569;line-height:1.6;margin-top:4px}.dev-acts{display:flex;gap:6px;flex-wrap:wrap}
.key-row{display:flex;gap:8px;flex-wrap:wrap}.key-row input{padding:8px 11px;border:1px solid #cbd5e1;border-radius:8px;font-size:13.5px;min-width:200px}
.tip{font-size:12px;color:var(--muted);margin-top:6px}@media(max-width:700px){.grid4{grid-template-columns:repeat(2,1fr)}}</style></head>
<body><header><div><h1>开封空气统计 App · 云端设备管理</h1><div class="sub">Cloudflare Workers + KV 永久免费授权中心</div></div>
<div style="display:flex;gap:8px"><button class="h-btn" onclick="loadStats()">刷新</button><button class="h-btn" onclick="logout()">退出登录</button></div></header>
<div class="wrap">
  <div class="warn" id="def-warn">当前仍在使用初始口令 <strong>123456</strong>，请在最下方修改为你自己的口令。</div>
  <div class="grid4">
    <div class="kpi online"><div class="k">当前在线设备(5分钟内)</div><div class="v" id="k-online">-</div></div>
    <div class="kpi"><div class="k">今日活跃设备数</div><div class="v" id="k-today">-</div></div>
    <div class="kpi"><div class="k">累计安装设备数</div><div class="v" id="k-total">-</div></div>
    <div class="kpi"><div class="k">已授权白名单</div><div class="v" id="k-approved">-</div></div>
  </div>
  <div class="card"><div class="row"><div><div style="font-size:15px;font-weight:700">App 设备访问锁 <span id="lock-badge" class="pill pill-open">加载中...</span></div>
  <div class="tip">开启锁定后，仅下方标记为「已授权」的手机可进入 App，陌生设备打开后只显示设备码并被拦截。</div></div>
  <button class="btn" id="btn-lock" onclick="toggleLock()">切换锁定</button></div></div>
  <div class="card"><div class="row" style="margin-bottom:10px"><h2 style="margin:0;font-size:15px">已登记的手机设备</h2><span class="tip" style="margin:0" id="sync-time">-</span></div>
  <div class="dev-list" id="dev-list">加载中...</div></div>
  <div class="card"><h2 style="margin:0 0 10px;font-size:15px">修改管理口令</h2><div class="key-row"><input type="password" id="new-key" placeholder="输入新口令（4~32位）"><button class="btn sec" onclick="changeKey()">保存新口令</button></div><div class="tip" id="key-tip">修改后需用新口令登录。</div></div>
</div>
<script>
let curData=null;
function esc(s){return String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
function loadStats(){fetch('/api/stats/data').then(r=>{if(r.status===401){location.reload();return null;}return r.json();}).then(d=>{if(!d||!d.ok)return;curData=d;render(d);});}
function render(d){
  document.getElementById('k-online').textContent=d.summary.online;
  document.getElementById('k-today').textContent=d.summary.today;
  document.getElementById('k-total').textContent=d.summary.total;
  document.getElementById('k-approved').textContent=d.summary.approved;
  document.getElementById('sync-time').textContent='最近刷新：'+d.server_time;
  document.getElementById('def-warn').style.display=d.is_default_key?'block':'none';
  const b=document.getElementById('lock-badge'),btn=document.getElementById('btn-lock');
  if(d.lock_enabled){b.className='pill pill-lock';b.textContent='🔒 已锁定（仅白名单可用）';btn.className='btn green';btn.textContent='关闭锁定（恢复开放）';}
  else{b.className='pill pill-open';b.textContent='🟢 开放模式（所有安装设备可用）';btn.className='btn red';btn.textContent='开启设备锁定';}
  const el=document.getElementById('dev-list');
  if(!d.devices.length){el.innerHTML='<div class="tip">暂无手机 App 上报记录</div>';return;}
  el.innerHTML=d.devices.map(dev=>{
    const on=dev.is_online?'<span class="pill pill-online">● 在线</span>':'';
    let st='<span class="pill pill-pending">待放行</span>';
    if(dev.status==='approved')st='<span class="pill pill-approved">已授权</span>';
    else if(dev.status==='banned')st='<span class="pill pill-banned">已拉黑</span>';
    const note=dev.note?'<span class="dev-note">（'+esc(dev.note)+'）</span>':'';
    let acts='';
    if(dev.status!=='approved')acts+='<button class="btn sm green" onclick="act(\\''+dev.did+'\\',\\'approve\\')">放行</button>';
    else acts+='<button class="btn sm amber" onclick="act(\\''+dev.did+'\\',\\'revoke\\')">取消授权</button>';
    if(dev.status!=='banned')acts+='<button class="btn sm red" onclick="act(\\''+dev.did+'\\',\\'ban\\')">拉黑</button>';
    else acts+='<button class="btn sm sec" onclick="act(\\''+dev.did+'\\',\\'revoke\\')">解封</button>';
    acts+='<button class="btn sm sec" onclick="ren(\\''+dev.did+'\\')">备注</button>';
    acts+='<button class="btn sm sec" onclick="delD(\\''+dev.did+'\\',\\''+esc(dev.code)+'\\')">删除</button>';
    return '<div class="dev-item"><div><div><span class="dev-code">'+esc(dev.code)+'</span> '+note+' '+on+' '+st+'</div>'
      +'<div class="dev-meta">设备：'+esc(dev.device_label)+' ｜ IP：'+esc(dev.ip||'未知')+(dev.app_version?' ｜ 版本：'+esc(dev.app_version):'')+'<br>打开次数：今日 '+dev.today_hits+' 次 / 累计 '+dev.hits+' 次 ｜ 最近活跃：'+esc(dev.last_seen)+'</div></div>'
      +'<div class="dev-acts">'+acts+'</div></div>';
  }).join('');
}
function toggleLock(){const v=!(curData&&curData.lock_enabled);if(!confirm(v?'开启锁定后只有已授权设备能打开App，确认吗？':'确认关闭锁定恢复开放？'))return;
  fetch('/api/stats/toggle_lock',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({lock_enabled:v})}).then(r=>r.json()).then(d=>{if(d.ok)render(d);});}
function act(did,action,note=''){fetch('/api/stats/device_action',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({did,action,note})}).then(r=>r.json()).then(d=>{if(d.ok)render(d);else alert(d.error||'操作失败');});}
function ren(did){const f=(curData&&curData.devices||[]).find(x=>x.did===did);const n=prompt('输入备注名（如：我的手机、同事iPhone）：',f?f.note:'');if(n!==null)act(did,'rename',n.trim());}
function delD(did,code){if(confirm('确定删除设备 '+code+' 吗？'))act(did,'delete');}
function changeKey(){const k=document.getElementById('new-key').value.trim(),t=document.getElementById('key-tip');if(k.length<4){t.textContent='至少4位';t.style.color='#dc2626';return;}
  fetch('/api/stats/change_key',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({new_key:k})}).then(r=>r.json()).then(d=>{if(d.ok){document.getElementById('new-key').value='';t.textContent='修改成功！';t.style.color='#16a34a';loadStats();}else{t.textContent=d.error||'失败';t.style.color='#dc2626';}});}
function logout(){fetch('/api/stats/logout',{method:'POST'}).then(()=>location.reload());}
loadStats();setInterval(loadStats,15000);
</script></body></html>`;
}
