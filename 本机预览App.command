#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本机双击预览「开封空气统计 5合1 手机 App」（端口 8095）
用于在 Mac 浏览器上直接预览和测试 mobile-app/www/ 的完整界面、SOAP 拉数与 Excel 导出功能。
"""
import json
import mimetypes
import os
import socket
import threading
import time
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from socketserver import ThreadingMixIn
from urllib.parse import urlparse

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
WWW_DIR = os.path.join(BASE_DIR, "mobile-app", "www")
SOAP_URL = "http://211.142.110.42:9874/AirData.asmx"
PORT = 8095


class ThreadingHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True
    allow_reuse_address = True


class PreviewHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send(self, body, ctype="text/html; charset=utf-8", status=200):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        path = urlparse(self.path).path
        if path in ("/", ""):
            path = "/index.html"
        if path == "/capacitor.js":
            self._send("// Browser preview stub\n", "application/javascript; charset=utf-8")
            return
        rel = os.path.normpath(path.lstrip("/"))
        if rel.startswith(".."):
            self._send("Forbidden", "text/plain", 403)
            return
        fp = os.path.join(WWW_DIR, rel)
        if not os.path.isfile(fp):
            self._send("Not Found", "text/plain", 404)
            return
        ctype, _ = mimetypes.guess_type(fp)
        if fp.endswith(".js"):
            ctype = "application/javascript; charset=utf-8"
        elif fp.endswith(".css"):
            ctype = "text/css; charset=utf-8"
        elif fp.endswith(".html"):
            ctype = "text/html; charset=utf-8"
        with open(fp, "rb") as f:
            self._send(f.read(), ctype or "application/octet-stream")

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/soap_proxy":
            length = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(length).decode("utf-8", errors="replace")
            try:
                body = json.loads(raw)
                op = str(body.get("op") or "").strip()
                soap_body = str(body.get("soap_body") or "")
                timeout = min(max(int(body.get("timeout") or 30), 5), 90)
                req = urllib.request.Request(
                    SOAP_URL,
                    data=soap_body.encode("utf-8"),
                    headers={
                        "User-Agent": "kSOAP/2.0",
                        "SOAPAction": f"http://www.comleader.com/{op}",
                        "Content-Type": "text/xml; charset=utf-8",
                    },
                    method="POST",
                )
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    xml = resp.read().decode("utf-8", errors="replace")
                self._send(json.dumps({"ok": True, "xml": xml}, ensure_ascii=False), "application/json; charset=utf-8")
            except Exception as e:
                self._send(json.dumps({"error": str(e)}, ensure_ascii=False), "application/json; charset=utf-8", 502)
            return
        self._send("Not Found", "text/plain", 404)


def main():
    port = PORT
    for cand in (PORT, PORT + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", cand)) != 0:
                port = cand
                break
    url = f"http://127.0.0.1:{port}/"
    srv = ThreadingHTTPServer(("0.0.0.0", port), PreviewHandler)
    print("=" * 56)
    print(f"开封空气统计 5合1 App 本机预览已启动：{url}")
    print("提示：按 F12 切换手机视图即可体验与真机一致的排版。关闭窗口停止。")
    print("=" * 56)
    if os.environ.get("NO_BROWSER") != "1":
        threading.Thread(target=lambda: (time.sleep(0.6), webbrowser.open(url)), daemon=True).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
