"""Static Velopack feed: serves releases.win.json and nupkg over HTTP."""
import os
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit, unquote

ROOT = Path(__file__).resolve().parent / "updates"
CHUNK = 1 << 20


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def do_GET(self):
        path = unquote(urlsplit(self.path).path)
        if path == "/healthz":
            self._send(b"ok", "text/plain; charset=utf-8", "no-store")
            return
        if path == "/":
            page = (
                '<!doctype html><html lang="zh-CN"><meta charset="utf-8">'
                '<title>PPT 校对助手更新源</title>'
                '<h1>PPT 校对助手 · 更新源</h1>'
                '<p>此站点为桌面客户端提供后台自动更新，当前版本 2026.11.3001。</p>'
                '<p>更新清单：<a href="/releases.win.json">releases.win.json</a></p>'
            ).encode()
            self._send(page, "text/html; charset=utf-8", "no-store")
            return
        # Only flat file names are served; no nested traversal.
        name = path.rsplit("/", 1)[-1]
        if not name or name in (".", ".."):
            self.send_error(404)
            return
        target = ROOT / name
        if not target.is_file() or target.parent != ROOT:
            self.send_error(404)
            return
        ctype = {
            ".json": "application/json; charset=utf-8",
            ".nupkg": "application/octet-stream",
            ".zip": "application/zip",
        }.get(target.suffix.lower(), "application/octet-stream")
        data = target.read_bytes()
        self._send(data, ctype, "no-store")

    def _send(self, data, ctype, cache):
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", cache)
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, fmt, *args):
        pass


if __name__ == "__main__":
    port = int(os.getenv("PORT", "8080"))
    ThreadingHTTPServer(("0.0.0.0", port), Handler).serve_forever()
