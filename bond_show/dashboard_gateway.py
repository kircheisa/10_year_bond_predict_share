#!/usr/bin/env python3
"""单端口统一入口（8080）：给互联网/隧道访问用。

路由规则：
- 路径以 /api/ 开头  -> 转发到本地新闻/信号代理 127.0.0.1:8001
- 其余静态资源        -> 转发到本地静态服务 127.0.0.1:8000

这样外部只需要暴露一个端口，页面与接口同源，前端无需跨端口请求。
"""

from __future__ import annotations

import http.client
import socketserver
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit

HOST = "0.0.0.0"
PORT = 8080
STATIC_HOST, STATIC_PORT = "127.0.0.1", 8000
API_HOST, API_PORT = "127.0.0.1", 8001

HOP_BY_HOP = {
    "connection", "keep-alive", "proxy-authenticate", "proxy-authorization",
    "te", "trailers", "transfer-encoding", "upgrade", "content-length",
}


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "BondDashboardGateway/1.0"

    def _proxy(self, method: str) -> None:
        is_api = urlsplit(self.path).path.startswith("/api/")
        host, port = (API_HOST, API_PORT) if is_api else (STATIC_HOST, STATIC_PORT)

        length = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(length) if length else None

        conn = http.client.HTTPConnection(host, port, timeout=90)
        headers = {k: v for k, v in self.headers.items() if k.lower() not in HOP_BY_HOP}
        try:
            conn.request(method, self.path, body=body, headers=headers)
            resp = conn.getresponse()
            data = resp.read()
            self.send_response(resp.status, resp.reason)
            for k, v in resp.getheaders():
                if k.lower() not in HOP_BY_HOP:
                    self.send_header(k, v)
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            if method != "HEAD":
                self.wfile.write(data)
        except Exception as exc:  # noqa: BLE001
            try:
                self.send_error(502, "Bad Gateway", str(exc))
            except Exception:
                pass
        finally:
            conn.close()

    def do_GET(self) -> None:
        self._proxy("GET")

    def do_HEAD(self) -> None:
        self._proxy("HEAD")

    def do_POST(self) -> None:
        self._proxy("POST")

    def log_message(self, fmt: str, *args) -> None:
        return


class Server(socketserver.ThreadingTCPServer):
    allow_reuse_address = True
    daemon_threads = True


def main() -> None:
    print(f"[INFO] Gateway listening on http://{HOST}:{PORT}")
    print(f"[INFO]   /api/*  -> {API_HOST}:{API_PORT}")
    print(f"[INFO]   others  -> {STATIC_HOST}:{STATIC_PORT}")
    ThreadingHTTPServer((HOST, PORT), Handler).serve_forever()


if __name__ == "__main__":
    main()
