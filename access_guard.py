#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
轻量级访客统计与设备访问锁（零第三方依赖）
- 两个服务（8088 与 8090）共用同一份状态文件：<base_dir>/访客与设备权限.json
- 使用 threading.Lock + fcntl.flock + 原子写入保证跨线程/跨进程一致性
"""
import datetime
import hashlib
import hmac
import html as html_lib
import json
import os
import re
import secrets
import tempfile
import threading
import time

try:
    import fcntl
except ImportError:
    fcntl = None

ONLINE_WINDOW_SEC = 300
DEFAULT_ADMIN_KEY = "123456"
TOKEN_SECRET = b"kaifeng-air-guard-v1"
DID_RE = re.compile(r"^[0-9a-f]{16}$")


def _hdr(handler, name):
    headers = getattr(handler, "headers", None)
    if headers is None:
        return ""
    val = headers.get(name)
    if val is not None:
        return str(val)
    low = name.lower()
    for k in headers.keys():
        if str(k).lower() == low:
            return str(headers.get(k) or "")
    return ""


def _parse_cookies(cookie_header):
    res = {}
    if not cookie_header:
        return res
    for part in str(cookie_header).split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            k = k.strip()
            if k:
                res[k] = v.strip()
    return res


def _extract_ip(handler):
    xff = _hdr(handler, "X-Forwarded-For")
    if xff:
        first = xff.split(",")[0].strip()
        if first:
            return first
    xri = _hdr(handler, "X-Real-IP").strip()
    if xri:
        return xri
    addr = getattr(handler, "client_address", None)
    if addr and len(addr) >= 1:
        return str(addr[0])
    return ""


def _is_local_direct(handler):
    if _hdr(handler, "X-Forwarded-For") or _hdr(handler, "X-Real-IP"):
        return False
    addr = getattr(handler, "client_address", None)
    ip = str(addr[0]) if addr and len(addr) >= 1 else ""
    if ip not in ("127.0.0.1", "::1", "::ffff:127.0.0.1"):
        return False
    host = _hdr(handler, "Host").strip().lower()
    if not host:
        return True
    if host.startswith("["):
        host_only = host.split("]")[0].lstrip("[")
    else:
        host_only = host.split(":")[0]
    return host_only in ("127.0.0.1", "localhost", "::1")


def parse_ua(ua):
    s = str(ua or "")
    sl = s.lower()
    if "iphone" in sl:
        os_name = "iPhone"
    elif "ipad" in sl:
        os_name = "iPad"
    elif "harmonyos" in sl:
        os_name = "鸿蒙"
    elif "android" in sl:
        os_name = "Android"
    elif "macintosh" in sl or "mac os x" in sl:
        os_name = "Mac"
    elif "windows" in sl:
        os_name = "Windows"
    elif "linux" in sl:
        os_name = "Linux"
    else:
        os_name = "未知设备"

    if "micromessenger" in sl:
        app = "微信"
    elif "qq/" in sl or "mqqbrowser" in sl:
        app = "QQ"
    elif "dingtalk" in sl:
        app = "钉钉"
    elif "edg/" in sl or "edga/" in sl or "edgios/" in sl:
        app = "Edge"
    elif "firefox" in sl or "fxios" in sl:
        app = "Firefox"
    elif "chrome" in sl or "crios" in sl:
        app = "Chrome"
    elif "safari" in sl:
        app = "Safari"
    else:
        app = "浏览器"
    return f"{os_name} · {app}"


def _admin_token(admin_key):
    return hmac.new(TOKEN_SECRET, str(admin_key).encode("utf-8"), hashlib.sha256).hexdigest()


class AccessGuard:
    def __init__(self, base_dir, site_name="空气质量统计"):
        self.base_dir = base_dir
        self.site_name = site_name
        self.state_path = os.path.join(base_dir, "访客与设备权限.json")
        self.lock_path = os.path.join(base_dir, "访客与设备权限.lock")
        self._thread_lock = threading.Lock()
        self._ensure_state_file()

    def _default_state(self):
        return {
            "admin_key": DEFAULT_ADMIN_KEY,
            "lock_enabled": False,
            "devices": {},
        }

    def _normalize_state(self, data):
        if not isinstance(data, dict):
            data = {}
        key = str(data.get("admin_key") or "").strip()
        if len(key) < 4:
            key = DEFAULT_ADMIN_KEY
        lock_enabled = bool(data.get("lock_enabled", False))
        devs = data.get("devices")
        if not isinstance(devs, dict):
            devs = {}
        return {
            "admin_key": key,
            "lock_enabled": lock_enabled,
            "devices": devs,
        }

    def _read_state_unlocked(self):
        if not os.path.exists(self.state_path):
            return self._default_state()
        try:
            with open(self.state_path, "r", encoding="utf-8") as f:
                return self._normalize_state(json.load(f))
        except Exception:
            return self._default_state()

    def _write_state_unlocked(self, state):
        os.makedirs(self.base_dir, exist_ok=True)
        fd, tmp_path = tempfile.mkstemp(prefix=".guard_", suffix=".tmp", dir=self.base_dir)
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(state, f, ensure_ascii=False, indent=2)
            os.replace(tmp_path, self.state_path)
        except Exception:
            try:
                if os.path.exists(tmp_path):
                    os.unlink(tmp_path)
            except Exception:
                pass
            raise

    def _with_state(self, fn, write=False):
        os.makedirs(self.base_dir, exist_ok=True)
        with self._thread_lock:
            lock_f = None
            try:
                lock_f = open(self.lock_path, "a+", encoding="utf-8")
                if fcntl is not None:
                    fcntl.flock(lock_f.fileno(), fcntl.LOCK_EX)
                state = self._read_state_unlocked()
                result, dirty = fn(state)
                if write and dirty:
                    self._write_state_unlocked(state)
                return result
            finally:
                if lock_f is not None:
                    try:
                        if fcntl is not None:
                            fcntl.flock(lock_f.fileno(), fcntl.LOCK_UN)
                    except Exception:
                        pass
                    try:
                        lock_f.close()
                    except Exception:
                        pass

    def _ensure_state_file(self):
        def init_fn(state):
            return None, not os.path.exists(self.state_path)
        self._with_state(init_fn, write=True)

    def _is_admin(self, cookies, admin_key):
        tok = cookies.get("air_admin", "")
        if not tok:
            return False
        expected = _admin_token(admin_key)
        return hmac.compare_digest(tok, expected)

    def _read_json_body(self, handler):
        raw_len = _hdr(handler, "Content-Length").strip()
        try:
            n = int(raw_len) if raw_len else 0
        except Exception:
            n = 0
        if n <= 0 or n > 65536:
            return {}
        rfile = getattr(handler, "rfile", None)
        if rfile is None:
            return {}
        try:
            raw = rfile.read(n).decode("utf-8", errors="replace")
            obj = json.loads(raw)
            return obj if isinstance(obj, dict) else {}
        except Exception:
            return {}

    def _send_raw(self, handler, body, ctype="text/html; charset=utf-8", status=200, extra_headers=None, cookies=None):
        data = body if isinstance(body, bytes) else str(body).encode("utf-8")
        handler.send_response(status)
        handler.send_header("Content-Type", ctype)
        handler.send_header("Content-Length", str(len(data)))
        handler.send_header("Cache-Control", "no-store")
        if extra_headers:
            for k, v in extra_headers.items():
                handler.send_header(k, v)
        if cookies:
            for c in cookies:
                handler.send_header("Set-Cookie", c)
        handler.end_headers()
        handler.wfile.write(data)

    def _send_json(self, handler, obj, status=200, cookies=None):
        self._send_raw(
            handler,
            json.dumps(obj, ensure_ascii=False),
            ctype="application/json; charset=utf-8",
            status=status,
            cookies=cookies,
        )

    def _send_redirect(self, handler, location, cookies=None):
        handler.send_response(302)
        handler.send_header("Location", location)
        handler.send_header("Content-Length", "0")
        handler.send_header("Cache-Control", "no-store")
        if cookies:
            for c in cookies:
                handler.send_header("Set-Cookie", c)
        handler.end_headers()

    def _did_cookie(self, did):
        return f"air_did={did}; Max-Age=31536000; Path=/; SameSite=Lax"

    def _admin_cookie(self, admin_key):
        tok = _admin_token(admin_key)
        return f"air_admin={tok}; Max-Age=2592000; Path=/; HttpOnly; SameSite=Lax"

    def _clear_admin_cookie(self):
        return "air_admin=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax"

    def _touch_device(self, state, did, handler, count_hit=False, auto_approve=False):
        now_dt = datetime.datetime.now()
        now_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
        today_str = now_dt.strftime("%Y-%m-%d")
        now_ts = time.time()
        ua = _hdr(handler, "User-Agent")
        ip = _extract_ip(handler)
        label = parse_ua(ua)

        devs = state["devices"]
        dev = devs.get(did)
        if not isinstance(dev, dict):
            dev = {
                "did": did,
                "code": f"DEV-{did[:6].upper()}",
                "note": "",
                "status": "approved" if auto_approve else "pending",
                "ua": ua,
                "device_label": label,
                "ip": ip,
                "sites": [self.site_name] if self.site_name else [],
                "first_seen": now_str,
                "last_seen": now_str,
                "last_ts": now_ts,
                "hits": 0,
                "today_date": today_str,
                "today_hits": 0,
            }
            devs[did] = dev
        else:
            dev["ua"] = ua or dev.get("ua", "")
            dev["device_label"] = label if ua else dev.get("device_label", "未知设备")
            if ip:
                dev["ip"] = ip
            sites = dev.get("sites")
            if not isinstance(sites, list):
                sites = []
            if self.site_name and self.site_name not in sites:
                sites.append(self.site_name)
            dev["sites"] = sites
            dev["last_seen"] = now_str
            dev["last_ts"] = now_ts
            if auto_approve:
                dev["status"] = "approved"

        if dev.get("today_date") != today_str:
            dev["today_date"] = today_str
            dev["today_hits"] = 0

        if count_hit:
            dev["hits"] = int(dev.get("hits", 0)) + 1
            dev["today_hits"] = int(dev.get("today_hits", 0)) + 1
        return dev

    def _resolve_did(self, cookies):
        did = cookies.get("air_did", "")
        if DID_RE.match(did):
            return did, False
        return secrets.token_hex(8), True

    def _build_stats_payload(self, state, cur_did):
        now_ts = time.time()
        today_str = datetime.datetime.now().strftime("%Y-%m-%d")
        devs_list = []
        online_cnt = 0
        today_cnt = 0
        approved_cnt = 0

        for did, raw in state["devices"].items():
            if not isinstance(raw, dict):
                continue
            last_ts = float(raw.get("last_ts") or 0.0)
            is_online = (now_ts - last_ts) <= ONLINE_WINDOW_SEC
            is_today = (raw.get("today_date") == today_str) or (str(raw.get("last_seen") or "")[:10] == today_str)
            status = raw.get("status", "pending")
            if status not in ("approved", "pending", "banned"):
                status = "pending"
            if is_online:
                online_cnt += 1
            if is_today:
                today_cnt += 1
            if status == "approved":
                approved_cnt += 1

            devs_list.append({
                "did": did,
                "code": raw.get("code") or f"DEV-{did[:6].upper()}",
                "note": raw.get("note", ""),
                "status": status,
                "device_label": raw.get("device_label", "未知设备"),
                "ip": raw.get("ip", ""),
                "sites": raw.get("sites", []),
                "first_seen": raw.get("first_seen", ""),
                "last_seen": raw.get("last_seen", ""),
                "last_ts": last_ts,
                "hits": int(raw.get("hits", 0)),
                "today_hits": int(raw.get("today_hits", 0)) if raw.get("today_date") == today_str else 0,
                "is_online": is_online,
                "is_today": is_today,
                "is_current": did == cur_did,
            })

        devs_list.sort(key=lambda d: (not d["is_online"], -d["last_ts"]))
        return {
            "ok": True,
            "lock_enabled": state["lock_enabled"],
            "is_default_key": state["admin_key"] == DEFAULT_ADMIN_KEY,
            "current_did": cur_did,
            "site_name": self.site_name,
            "summary": {
                "online": online_cnt,
                "today": today_cnt,
                "total": len(devs_list),
                "approved": approved_cnt,
            },
            "devices": devs_list,
            "server_time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    def handle_request(self, handler, method, path, qs):
        """
        返回 True 表示请求已由 AccessGuard 响应（可能是 /stats 后台、/api/heartbeat 或 403 拦截）；
        返回 False 表示放行，业务路由可继续处理。
        """
        if path == "/api/whoami":
            return False

        cookies = _parse_cookies(_hdr(handler, "Cookie"))
        did, is_new_did = self._resolve_did(cookies)
        set_cookies = [self._did_cookie(did)] if is_new_did else []

        # ---------- 隐藏后台页面 ----------
        if path == "/stats":
            key_param = qs.get("key", [""])[0].strip()
            if key_param:
                def check_key(state):
                    if hmac.compare_digest(key_param, state["admin_key"]):
                        self._touch_device(state, did, handler, count_hit=False, auto_approve=True)
                        return state["admin_key"], True
                    return None, False

                ok_key = self._with_state(check_key, write=True)
                if ok_key is not None:
                    set_cookies.append(self._admin_cookie(ok_key))
                    self._send_redirect(handler, "/stats", cookies=set_cookies)
                    return True
                self._send_raw(handler, _render_login_html(self.site_name, err="管理口令错误，请重试"), cookies=set_cookies)
                return True

            def check_admin(state):
                is_adm = self._is_admin(cookies, state["admin_key"])
                if is_adm:
                    self._touch_device(state, did, handler, count_hit=False, auto_approve=False)
                return is_adm, is_adm

            is_adm = self._with_state(check_admin, write=True)
            if not is_adm:
                self._send_raw(handler, _render_login_html(self.site_name), cookies=set_cookies)
                return True
            self._send_raw(handler, _render_stats_html(self.site_name), cookies=set_cookies)
            return True

        # ---------- 后台登录 / 登出 ----------
        if path == "/api/stats/login" and method == "POST":
            body = self._read_json_body(handler)
            key_in = str(body.get("key") or "").strip()

            def do_login(state):
                if not key_in or not hmac.compare_digest(key_in, state["admin_key"]):
                    return None, False
                self._touch_device(state, did, handler, count_hit=False, auto_approve=True)
                return state["admin_key"], True

            ok_key = self._with_state(do_login, write=True)
            if ok_key is None:
                self._send_json(handler, {"error": "管理口令错误"}, status=403, cookies=set_cookies)
                return True
            set_cookies.append(self._admin_cookie(ok_key))
            self._send_json(handler, {"ok": True}, cookies=set_cookies)
            return True

        if path == "/api/stats/logout" and method == "POST":
            set_cookies.append(self._clear_admin_cookie())
            self._send_json(handler, {"ok": True}, cookies=set_cookies)
            return True

        # ---------- 后台鉴权 API ----------
        if path.startswith("/api/stats/"):
            if path == "/api/stats/data" and method == "GET":
                def get_data(state):
                    if not self._is_admin(cookies, state["admin_key"]):
                        return None, False
                    self._touch_device(state, did, handler, count_hit=False, auto_approve=False)
                    return self._build_stats_payload(state, did), True

                payload = self._with_state(get_data, write=True)
                if payload is None:
                    self._send_json(handler, {"error": "未登录或会话已失效"}, status=401, cookies=set_cookies)
                    return True
                self._send_json(handler, payload, cookies=set_cookies)
                return True

            if path == "/api/stats/toggle_lock" and method == "POST":
                body = self._read_json_body(handler)

                def toggle_fn(state):
                    if not self._is_admin(cookies, state["admin_key"]):
                        return None, False
                    if "lock_enabled" in body:
                        new_val = bool(body["lock_enabled"])
                    else:
                        new_val = not bool(state["lock_enabled"])
                    state["lock_enabled"] = new_val
                    if new_val:
                        self._touch_device(state, did, handler, count_hit=False, auto_approve=True)
                    return self._build_stats_payload(state, did), True

                payload = self._with_state(toggle_fn, write=True)
                if payload is None:
                    self._send_json(handler, {"error": "未登录或会话已失效"}, status=401, cookies=set_cookies)
                    return True
                self._send_json(handler, payload, cookies=set_cookies)
                return True

            if path == "/api/stats/device_action" and method == "POST":
                body = self._read_json_body(handler)
                target_did = str(body.get("did") or "").strip()
                action = str(body.get("action") or "").strip()
                note = str(body.get("note") or "").strip()[:40]

                def action_fn(state):
                    if not self._is_admin(cookies, state["admin_key"]):
                        return ("unauth", None), False
                    devs = state["devices"]
                    if target_did not in devs:
                        return ("not_found", None), False
                    if state["lock_enabled"] and target_did == did and action in ("revoke", "ban", "delete"):
                        return ("self_lock", None), False
                    if action == "approve":
                        devs[target_did]["status"] = "approved"
                    elif action == "revoke":
                        devs[target_did]["status"] = "pending"
                    elif action == "ban":
                        devs[target_did]["status"] = "banned"
                    elif action == "rename":
                        devs[target_did]["note"] = note
                    elif action == "delete":
                        del devs[target_did]
                    else:
                        return ("bad_action", None), False
                    return ("ok", self._build_stats_payload(state, did)), True

                kind, payload = self._with_state(action_fn, write=True)
                if kind == "unauth":
                    self._send_json(handler, {"error": "未登录或会话已失效"}, status=401, cookies=set_cookies)
                elif kind == "not_found":
                    self._send_json(handler, {"error": "设备不存在"}, status=404, cookies=set_cookies)
                elif kind == "self_lock":
                    self._send_json(handler, {"error": "锁定模式下不能禁用或删除当前正在操作的设备"}, status=400, cookies=set_cookies)
                elif kind == "bad_action":
                    self._send_json(handler, {"error": "不支持的操作类型"}, status=400, cookies=set_cookies)
                else:
                    self._send_json(handler, payload, cookies=set_cookies)
                return True

            if path == "/api/stats/change_key" and method == "POST":
                body = self._read_json_body(handler)
                new_key = str(body.get("new_key") or "").strip()
                if len(new_key) < 4 or len(new_key) > 32:
                    self._send_json(handler, {"error": "新口令长度需在 4~32 位之间"}, status=400, cookies=set_cookies)
                    return True

                def chkey_fn(state):
                    if not self._is_admin(cookies, state["admin_key"]):
                        return None, False
                    state["admin_key"] = new_key
                    self._touch_device(state, did, handler, count_hit=False, auto_approve=True)
                    return state["admin_key"], True

                saved_key = self._with_state(chkey_fn, write=True)
                if saved_key is None:
                    self._send_json(handler, {"error": "未登录或会话已失效"}, status=401, cookies=set_cookies)
                    return True
                set_cookies.append(self._admin_cookie(saved_key))
                self._send_json(handler, {"ok": True}, cookies=set_cookies)
                return True

            self._send_json(handler, {"error": "Not Found"}, status=404, cookies=set_cookies)
            return True

        # ---------- 心跳包 ----------
        if path == "/api/heartbeat":
            local_direct = _is_local_direct(handler)

            def hb_fn(state):
                dev = self._touch_device(state, did, handler, count_hit=False, auto_approve=False)
                status = dev.get("status", "pending")
                blocked = (not local_direct) and (
                    status == "banned" or (bool(state["lock_enabled"]) and status != "approved")
                )
                return blocked, True

            blocked = self._with_state(hb_fn, write=True)
            self._send_json(handler, {"ok": True, "blocked": blocked}, status=200, cookies=set_cookies)
            return True

        # ---------- 常规页面与业务 API 访问控制 ----------
        local_direct = _is_local_direct(handler)
        count_hit = path in ("/", "/index.html")

        def visit_fn(state):
            is_new_rec = did not in state["devices"]
            dev = self._touch_device(
                state,
                did,
                handler,
                count_hit=(count_hit or is_new_rec),
                auto_approve=False,
            )
            status = dev.get("status", "pending")
            blocked = (not local_direct) and (
                status == "banned" or (bool(state["lock_enabled"]) and status != "approved")
            )
            return (
                blocked,
                status,
                dev.get("code", f"DEV-{did[:6].upper()}"),
                dev.get("device_label", "未知设备"),
                dev.get("ip", ""),
            ), True

        blocked, status, code, label, ip = self._with_state(visit_fn, write=True)
        if blocked:
            if path.startswith("/api/"):
                msg = "该设备已被管理员拉黑" if status == "banned" else f"网站已开启访问锁定，请联系管理员在后台放行设备（设备码：{code}）"
                self._send_json(handler, {"error": msg, "code": code, "blocked": True}, status=403, cookies=set_cookies)
            else:
                self._send_raw(
                    handler,
                    _render_blocked_html(self.site_name, code, label, ip, is_banned=(status == "banned")),
                    status=403,
                    cookies=set_cookies,
                )
            return True

        if set_cookies:
            handler._guard_cookies = set_cookies
        return False


def _render_blocked_html(site_name, code, label, ip, is_banned=False):
    s_name = html_lib.escape(site_name)
    s_code = html_lib.escape(code)
    s_label = html_lib.escape(label)
    s_ip = html_lib.escape(ip or "未知")
    title = "访问受限（设备未授权）" if not is_banned else "访问已被禁止"
    desc = (
        "当前网站已开启「设备锁定模式」，仅管理员授权的白名单设备可访问。请将下方设备码发给管理员放行。"
        if not is_banned
        else "当前设备已被管理员加入黑名单，无法访问本站数据。"
    )
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title} - {s_name}</title>
<style>
  *{{box-sizing:border-box}}
  body{{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:18px;background:linear-gradient(160deg,#eff6ff 0%,#f8fafc 100%);font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;color:#1e293b}}
  .box{{width:100%;max-width:440px;background:#fff;border:1px solid #e2e8f0;border-radius:16px;padding:28px 22px;box-shadow:0 10px 30px rgba(15,23,42,.08);text-align:center}}
  .icon{{font-size:44px;margin-bottom:8px}}
  h1{{margin:0 0 10px;font-size:19px;color:#0f172a}}
  p{{margin:0 0 18px;font-size:13.5px;color:#475569;line-height:1.6}}
  .info{{background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:14px;text-align:left;font-size:13px;margin-bottom:18px}}
  .info div{{display:flex;justify-content:space-between;padding:4px 0;gap:12px}}
  .info .k{{color:#64748b}}
  .info .v{{font-weight:700;color:#0f172a;word-break:break-all}}
  .code-pill{{background:#dbeafe;color:#1d4ed8;padding:2px 10px;border-radius:999px;font-family:ui-monospace,monospace}}
  .btn{{display:inline-block;width:100%;padding:11px 16px;border:none;border-radius:10px;background:#2563eb;color:#fff;font-size:14px;font-weight:700;cursor:pointer}}
  .btn:active{{opacity:.9}}
  .adm{{margin-top:14px;font-size:12px}}
  .adm a{{color:#64748b;text-decoration:none}}
  .adm a:hover{{text-decoration:underline;color:#2563eb}}
</style>
</head>
<body>
  <div class="box">
    <div class="icon">{"⛔" if is_banned else "🔒"}</div>
    <h1>{title}</h1>
    <p>{desc}</p>
    <div class="info">
      <div><span class="k">站点</span><span class="v">{s_name}</span></div>
      <div><span class="k">设备识别码</span><span class="v"><span class="code-pill">{s_code}</span></span></div>
      <div><span class="k">设备类型</span><span class="v">{s_label}</span></div>
      <div><span class="k">来访 IP</span><span class="v">{s_ip}</span></div>
    </div>
    <button class="btn" onclick="location.reload()">已放行？点此重新检查权限</button>
    <div class="adm"><a href="/stats">管理员入口</a></div>
  </div>
</body>
</html>"""


def _render_login_html(site_name, err=""):
    s_name = html_lib.escape(site_name)
    err_html = f'<div class="err">{html_lib.escape(err)}</div>' if err else ""
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>访客统计与设备锁登录 - {s_name}</title>
<style>
  *{{box-sizing:border-box}}
  body{{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:18px;background:linear-gradient(160deg,#0f172a 0%,#1e3a8a 100%);font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;color:#1e293b}}
  .card{{width:100%;max-width:380px;background:#fff;border-radius:16px;padding:26px 22px;box-shadow:0 16px 36px rgba(0,0,0,.25)}}
  h1{{margin:0 0 6px;font-size:18px;color:#0f172a}}
  .sub{{margin:0 0 18px;font-size:12.5px;color:#64748b}}
  input{{width:100%;padding:11px 12px;border:1px solid #cbd5e1;border-radius:10px;font-size:15px;outline:none;margin-bottom:12px}}
  input:focus{{border-color:#2563eb;box-shadow:0 0 0 3px rgba(37,99,235,.15)}}
  button{{width:100%;padding:11px;border:none;border-radius:10px;background:#2563eb;color:#fff;font-size:14.5px;font-weight:700;cursor:pointer}}
  .err{{background:#fee2e2;color:#b91c1c;border:1px solid #fecaca;padding:8px 10px;border-radius:8px;font-size:12.5px;margin-bottom:12px}}
  .back{{text-align:center;margin-top:14px;font-size:12px}}
  .back a{{color:#64748b;text-decoration:none}}
</style>
</head>
<body>
  <div class="card">
    <h1>访客统计与访问控制</h1>
    <div class="sub">{s_name} · 管理员后台</div>
    <div id="msg">{err_html}</div>
    <form onsubmit="return doLogin(event)">
      <input type="password" id="key" placeholder="请输入管理口令（初始：123456）" autofocus>
      <button type="submit" id="btn">登录管理后台</button>
    </form>
    <div class="back"><a href="/">返回首页</a></div>
  </div>
<script>
function doLogin(e){{
  e.preventDefault();
  const key = document.getElementById('key').value.trim();
  if(!key){{ document.getElementById('msg').innerHTML='<div class="err">请输入口令</div>'; return false; }}
  document.getElementById('btn').disabled = true;
  fetch('/api/stats/login', {{
    method:'POST',
    headers:{{'Content-Type':'application/json'}},
    body: JSON.stringify({{key}})
  }})
  .then(r=>r.json().then(d=>({{ok:r.ok, d}})))
  .then(res=>{{
    if(res.ok && res.d.ok){{ location.href='/stats'; }}
    else{{
      document.getElementById('msg').innerHTML=`<div class="err">${{res.d.error || '登录失败'}}</div>`;
      document.getElementById('btn').disabled = false;
    }}
  }})
  .catch(err=>{{
    document.getElementById('msg').innerHTML=`<div class="err">请求异常：${{err}}</div>`;
    document.getElementById('btn').disabled = false;
  }});
  return false;
}}
</script>
</body>
</html>"""


def _render_stats_html(site_name):
    s_name = html_lib.escape(site_name)
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>访客统计与设备管理 - {s_name}</title>
<style>
  :root{{--bg:#f1f5f9;--card:#fff;--border:#e2e8f0;--navy:#0f172a;--blue:#2563eb;--green:#16a34a;--red:#dc2626;--amber:#d97706;--muted:#64748b}}
  *{{box-sizing:border-box}}
  body{{margin:0;background:var(--bg);color:var(--navy);font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;padding-bottom:36px}}
  header{{background:linear-gradient(135deg,#0f172a 0%,#1e40af 100%);color:#fff;padding:16px 18px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px}}
  header h1{{margin:0;font-size:17px}}
  header .sub{{font-size:12px;opacity:.85;margin-top:2px}}
  .h-actions{{display:flex;gap:8px}}
  .h-btn{{background:rgba(255,255,255,.15);color:#fff;border:1px solid rgba(255,255,255,.25);border-radius:8px;padding:6px 12px;font-size:12.5px;font-weight:600;text-decoration:none;cursor:pointer}}
  .wrap{{max-width:1100px;margin:0 auto;padding:16px 14px}}
  .warn-banner{{background:#fef3c7;border:1px solid #fcd34d;color:#92400e;border-radius:10px;padding:10px 14px;font-size:13px;margin-bottom:14px;display:none}}
  .grid4{{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:14px}}
  .kpi{{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:14px}}
  .kpi .k{{font-size:12px;color:var(--muted)}}
  .kpi .v{{font-size:26px;font-weight:800;margin-top:4px;color:var(--navy)}}
  .kpi.online .v{{color:var(--green)}}
  .card{{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:16px;margin-bottom:14px;box-shadow:0 2px 8px rgba(15,23,42,.04)}}
  .lock-row{{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}}
  .lock-title{{font-size:15px;font-weight:700;display:flex;align-items:center;gap:8px;flex-wrap:wrap}}
  .lock-desc{{font-size:12.5px;color:var(--muted);margin-top:4px}}
  .pill{{display:inline-block;padding:2px 9px;border-radius:999px;font-size:11.5px;font-weight:700}}
  .pill-open{{background:#dcfce7;color:#15803d}}
  .pill-lock{{background:#fee2e2;color:#b91c1c}}
  .pill-online{{background:#dcfce7;color:#15803d}}
  .pill-approved{{background:#dbeafe;color:#1d4ed8}}
  .pill-pending{{background:#fef3c7;color:#b45309}}
  .pill-banned{{background:#fee2e2;color:#b91c1c}}
  .pill-cur{{background:#ede9fe;color:#6d28d9}}
  .btn{{border:none;border-radius:8px;padding:8px 14px;font-size:13px;font-weight:700;cursor:pointer;color:#fff;background:var(--blue)}}
  .btn.green{{background:var(--green)}}
  .btn.red{{background:var(--red)}}
  .btn.amber{{background:var(--amber)}}
  .btn.sec{{background:#475569}}
  .btn.sm{{padding:5px 10px;font-size:12px;border-radius:6px}}
  .btn:disabled{{opacity:.5;cursor:not-allowed}}
  .dev-head{{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:12px}}
  .dev-head h2{{margin:0;font-size:15px}}
  .dev-list{{display:flex;flex-direction:column;gap:10px}}
  .dev-item{{border:1px solid var(--border);border-radius:12px;padding:12px 14px;background:#fff;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}}
  .dev-item.cur{{border-color:#93c5fd;background:#f8faff}}
  .dev-main{{min-width:240px;flex:1}}
  .dev-top{{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:6px}}
  .dev-code{{font-family:ui-monospace,monospace;font-weight:800;font-size:13.5px;color:#0f172a}}
  .dev-note{{font-weight:700;color:#1e40af;font-size:13.5px}}
  .dev-meta{{font-size:12px;color:#475569;line-height:1.6}}
  .dev-acts{{display:flex;gap:6px;flex-wrap:wrap}}
  .key-row{{display:flex;gap:8px;flex-wrap:wrap;align-items:center}}
  .key-row input{{padding:8px 11px;border:1px solid #cbd5e1;border-radius:8px;font-size:13.5px;min-width:210px}}
  .tip{{font-size:12.5px;color:var(--muted);margin-top:8px}}
  @media (max-width:700px){{
    .grid4{{grid-template-columns:repeat(2,1fr)}}
  }}
</style>
</head>
<body>
<header>
  <div>
    <h1>访客统计与设备访问管理</h1>
    <div class="sub">当前入口：{s_name}（8088 与 8090 共用设备授权库）</div>
  </div>
  <div class="h-actions">
    <a class="h-btn" href="/">返回首页</a>
    <button class="h-btn" onclick="loadStats()">刷新</button>
    <button class="h-btn" onclick="logout()">退出登录</button>
  </div>
</header>

<div class="wrap">
  <div class="warn-banner" id="default-key-warn">当前仍在使用初始口令 <strong>123456</strong>，建议在下方修改为你自己的管理口令。</div>

  <div class="grid4">
    <div class="kpi online"><div class="k">当前在线设备（5分钟内）</div><div class="v" id="k-online">-</div></div>
    <div class="kpi"><div class="k">今日访问设备数</div><div class="v" id="k-today">-</div></div>
    <div class="kpi"><div class="k">累计访问设备数</div><div class="v" id="k-total">-</div></div>
    <div class="kpi"><div class="k">已授权白名单设备</div><div class="v" id="k-approved">-</div></div>
  </div>

  <div class="card">
    <div class="lock-row">
      <div>
        <div class="lock-title">访问锁定控制 <span id="lock-badge" class="pill pill-open">加载中...</span></div>
        <div class="lock-desc" id="lock-desc">开启锁定后，仅下方标记为「已授权」的设备及本机（127.0.0.1）可打开网页，其他设备将被拦截并提示设备码。</div>
      </div>
      <button class="btn" id="btn-lock" onclick="toggleLock()">切换锁定状态</button>
    </div>
  </div>

  <div class="card">
    <div class="dev-head">
      <h2>访问设备列表</h2>
      <span class="tip" style="margin:0" id="sync-time">最近刷新：-</span>
    </div>
    <div class="tip" style="margin:0 0 10px">提示：8088 与 8090 若通过两个不同 cpolar 域名访问，浏览器会分别分配独立的设备码；在某设备通过 /stats?key=口令 登录后会自动授权当前设备。</div>
    <div class="dev-list" id="dev-list">加载中...</div>
  </div>

  <div class="card">
    <h2 style="margin:0 0 10px;font-size:15px">修改管理口令</h2>
    <div class="key-row">
      <input type="password" id="new-key" placeholder="输入新口令（4~32位）">
      <button class="btn sec" onclick="changeKey()">保存新口令</button>
    </div>
    <div class="tip" id="key-tip">修改口令后，其他已登录管理后台的浏览器需使用新口令重新登录。</div>
  </div>
</div>

<script>
let curData = null;

function esc(s){{
  return String(s ?? '').replace(/[&<>"']/g, c=>({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[c]));
}}

function loadStats(){{
  fetch('/api/stats/data')
    .then(r=>{{
      if(r.status === 401){{ location.reload(); return null; }}
      return r.json();
    }})
    .then(d=>{{
      if(!d || !d.ok) return;
      curData = d;
      renderStats(d);
    }})
    .catch(err=>{{ console.error(err); }});
}}

function renderStats(d){{
  document.getElementById('k-online').textContent = d.summary.online;
  document.getElementById('k-today').textContent = d.summary.today;
  document.getElementById('k-total').textContent = d.summary.total;
  document.getElementById('k-approved').textContent = d.summary.approved;
  document.getElementById('sync-time').textContent = '最近刷新：' + d.server_time;
  document.getElementById('default-key-warn').style.display = d.is_default_key ? 'block' : 'none';

  const badge = document.getElementById('lock-badge');
  const btn = document.getElementById('btn-lock');
  if(d.lock_enabled){{
    badge.className = 'pill pill-lock';
    badge.textContent = '🔒 已锁定（仅白名单可访问）';
    btn.className = 'btn green';
    btn.textContent = '关闭锁定（恢复开放）';
  }}else{{
    badge.className = 'pill pill-open';
    badge.textContent = '🟢 开放模式（所有人可访问）';
    btn.className = 'btn red';
    btn.textContent = '开启访问锁定';
  }}

  const list = document.getElementById('dev-list');
  if(!d.devices.length){{
    list.innerHTML = '<div class="tip">暂无外网访客设备记录</div>';
    return;
  }}
  list.innerHTML = d.devices.map(dev=>{{
    const onlinePill = dev.is_online ? '<span class="pill pill-online">● 在线</span>' : '';
    const curPill = dev.is_current ? '<span class="pill pill-cur">当前设备</span>' : '';
    let stPill = '<span class="pill pill-pending">待放行</span>';
    if(dev.status === 'approved') stPill = '<span class="pill pill-approved">已授权</span>';
    else if(dev.status === 'banned') stPill = '<span class="pill pill-banned">已拉黑</span>';

    const noteHtml = dev.note ? `<span class="dev-note">（${{esc(dev.note)}}）</span>` : '';
    const sitesStr = (dev.sites && dev.sites.length) ? dev.sites.join(' / ') : '-';

    let acts = '';
    if(dev.status !== 'approved'){{
      acts += `<button class="btn sm green" onclick="devAction('${{dev.did}}','approve')">放行</button>`;
    }}else{{
      acts += `<button class="btn sm amber" onclick="devAction('${{dev.did}}','revoke')">取消授权</button>`;
    }}
    if(dev.status !== 'banned'){{
      acts += `<button class="btn sm red" onclick="devAction('${{dev.did}}','ban')">拉黑</button>`;
    }}else{{
      acts += `<button class="btn sm sec" onclick="devAction('${{dev.did}}','revoke')">移出黑名单</button>`;
    }}
    acts += `<button class="btn sm sec" onclick="renameDev('${{dev.did}}')">备注</button>`;
    acts += `<button class="btn sm sec" onclick="delDev('${{dev.did}}','${{esc(dev.code)}}')">删除</button>`;

    return `<div class="dev-item ${{dev.is_current ? 'cur' : ''}}">
      <div class="dev-main">
        <div class="dev-top">
          <span class="dev-code">${{esc(dev.code)}}</span>
          ${{noteHtml}}${{onlinePill}}${{stPill}}${{curPill}}
        </div>
        <div class="dev-meta">
          设备：${{esc(dev.device_label)}} ｜ IP：${{esc(dev.ip || '未知')}} ｜ 站点：${{esc(sitesStr)}}<br>
          访问：今日 ${{dev.today_hits}} 次 / 累计 ${{dev.hits}} 次 ｜ 最近活跃：${{esc(dev.last_seen)}}
        </div>
      </div>
      <div class="dev-acts">${{acts}}</div>
    </div>`;
  }}).join('');
}}

function toggleLock(){{
  const nextVal = !(curData && curData.lock_enabled);
  const msg = nextVal
    ? '确定开启「访问锁定」吗？开启后只有「已授权」设备能访问，你的当前设备会自动设为已授权。'
    : '确定关闭访问锁定、恢复开放访问吗？（已拉黑的设备仍会被拦截）';
  if(!confirm(msg)) return;
  fetch('/api/stats/toggle_lock', {{
    method:'POST',
    headers:{{'Content-Type':'application/json'}},
    body: JSON.stringify({{lock_enabled: nextVal}})
  }})
  .then(r=>r.json())
  .then(d=>{{ if(d.ok) renderStats(d); else alert(d.error || '操作失败'); }});
}}

function devAction(did, action, note=''){{
  fetch('/api/stats/device_action', {{
    method:'POST',
    headers:{{'Content-Type':'application/json'}},
    body: JSON.stringify({{did, action, note}})
  }})
  .then(r=>r.json())
  .then(d=>{{ if(d.ok) renderStats(d); else alert(d.error || '操作失败'); }});
}}

function renameDev(did){{
  const found = (curData && curData.devices || []).find(x=>x.did === did);
  const oldNote = found ? (found.note || '') : '';
  const n = prompt('输入该设备的备注名称（如：我的手机、办公室电脑）：', oldNote);
  if(n === null) return;
  devAction(did, 'rename', n.trim());
}}

function delDev(did, code){{
  if(!confirm(`确定从列表中删除设备 ${{code}} 吗？`)) return;
  devAction(did, 'delete');
}}

function changeKey(){{
  const new_key = document.getElementById('new-key').value.trim();
  const tip = document.getElementById('key-tip');
  if(new_key.length < 4){{ tip.textContent = '新口令至少需要 4 位！'; tip.style.color = '#dc2626'; return; }}
  fetch('/api/stats/change_key', {{
    method:'POST',
    headers:{{'Content-Type':'application/json'}},
    body: JSON.stringify({{new_key}})
  }})
  .then(r=>r.json())
  .then(d=>{{
    if(d.ok){{
      document.getElementById('new-key').value = '';
      tip.textContent = '口令修改成功！';
      tip.style.color = '#16a34a';
      loadStats();
    }}else{{
      tip.textContent = d.error || '修改失败';
      tip.style.color = '#dc2626';
    }}
  }});
}}

function logout(){{
  fetch('/api/stats/logout', {{method:'POST'}}).then(()=>location.reload());
}}

loadStats();
setInterval(loadStats, 15000);
</script>
</body>
</html>"""
