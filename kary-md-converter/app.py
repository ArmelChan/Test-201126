"""KARY Markdown 轉檔工具：本機伺服器。

只監聽 127.0.0.1（同一部電腦），檔案由瀏覽器直接交給本機程式，在記憶體內轉換，
不寫暫存檔、不連接外部網絡。關閉此視窗即停止。

用法：python app.py [--port 8765] [--no-browser]
"""

from __future__ import annotations

import argparse
import errno
import json
import os
import sys
import threading
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote

import converter

APP_NAME = "KARY Markdown 轉檔工具"
VERSION = "1.0.0"
STATIC = Path(__file__).resolve().parent / "static"
DEFAULT_PORT = 8765

# 頁面只可連回本機伺服器；瀏覽器會封鎖任何對外連線
CSP = (
    "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
    "connect-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'none'; frame-ancestors 'none'"
)


class Handler(BaseHTTPRequestHandler):
    server_version = "KARY-MD/" + VERSION
    sys_version = ""

    # ---- helpers -----------------------------------------------------------
    def _allowed_host(self) -> bool:
        """防止其他網站經 DNS rebinding 呼叫本機服務。"""
        port = self.server.server_address[1]
        return self.headers.get("Host", "") in {f"127.0.0.1:{port}", f"localhost:{port}"}

    def _send(self, status: int, body: bytes, content_type: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", CSP)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, status: int, payload: dict) -> None:
        self._send(status, json.dumps(payload, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _error(self, status: int, code: str, message: str) -> None:
        self._json(status, {"ok": False, "code": code, "message": message})

    def log_message(self, fmt: str, *args) -> None:  # 安靜一點，只記錄轉檔結果
        pass

    # ---- routes ------------------------------------------------------------
    def do_GET(self) -> None:
        if not self._allowed_host():
            return self._error(HTTPStatus.FORBIDDEN, "FORBIDDEN", "只接受本機連線。")
        path = self.path.split("?", 1)[0]
        if path in ("/", "/index.html"):
            return self._send(HTTPStatus.OK, (STATIC / "index.html").read_bytes(), "text/html; charset=utf-8")
        if path == "/api/health":
            return self._json(HTTPStatus.OK, {"ok": True, "app": APP_NAME, "version": VERSION,
                                              "max_mb": converter.MAX_BYTES // 1024 // 1024})
        self._error(HTTPStatus.NOT_FOUND, "NOT_FOUND", "找不到頁面。")

    def do_POST(self) -> None:
        if not self._allowed_host():
            return self._error(HTTPStatus.FORBIDDEN, "FORBIDDEN", "只接受本機連線。")
        if self.path != "/api/convert":
            return self._error(HTTPStatus.NOT_FOUND, "NOT_FOUND", "找不到頁面。")
        origin = self.headers.get("Origin")
        if origin and origin != f"http://{self.headers.get('Host')}":
            return self._error(HTTPStatus.FORBIDDEN, "FORBIDDEN", "只接受本機頁面發出的請求。")
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            return self._error(HTTPStatus.LENGTH_REQUIRED, "LENGTH_REQUIRED", "請求缺少檔案大小。")
        if length > converter.MAX_BYTES:
            self.close_connection = True
            return self._error(HTTPStatus.REQUEST_ENTITY_TOO_LARGE, "TOO_LARGE",
                               f"檔案超過 {converter.MAX_BYTES // 1024 // 1024} MB 上限。")
        filename = unquote(self.headers.get("X-Filename", ""))
        if not filename:
            return self._error(HTTPStatus.BAD_REQUEST, "NO_FILENAME", "請求缺少檔案名稱。")
        data = self.rfile.read(length)

        try:
            result = converter.convert_file(data, filename)
        except converter.ConversionError as exc:
            print(f"  ✗ {filename}：{exc.message}", flush=True)
            return self._error(exc.http_status, exc.code, exc.message)
        except Exception as exc:  # 未預期錯誤：照樣回覆，不令伺服器停止
            print(f"  ✗ {filename}：{type(exc).__name__}: {exc}", flush=True)
            return self._error(HTTPStatus.INTERNAL_SERVER_ERROR, "INTERNAL", f"轉換時發生錯誤（{type(exc).__name__}）。")
        note = f"，{len(result.warnings)} 項提示" if result.warnings else ""
        print(f"  ✓ {filename} → {result.output_filename}（{result.stats.get('characters', 0):,} 字元{note}）", flush=True)
        self._json(HTTPStatus.OK, {"ok": True, **result.to_dict()})


class LocalServer(ThreadingHTTPServer):
    daemon_threads = True
    # Windows 的 SO_REUSEADDR 容許兩個程式同時佔用同一連接埠，所以 Windows 上關閉
    allow_reuse_address = os.name != "nt"


def _bind(port: int) -> LocalServer:
    for p in ([0] if port == 0 else [port, *range(port + 1, port + 11), 0]):
        try:
            return LocalServer(("127.0.0.1", p), Handler)
        except OSError as exc:
            if exc.errno not in (errno.EADDRINUSE, getattr(errno, "WSAEADDRINUSE", -1), errno.EACCES):
                raise
    raise SystemExit("找不到可用的本機連接埠。")


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--no-browser", action="store_true", help="啟動後不自動開啟瀏覽器")
    args = parser.parse_args(argv)

    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")  # Windows 舊式主控台亦可顯示中文
        except Exception:
            pass

    httpd = _bind(args.port)
    url = f"http://127.0.0.1:{httpd.server_address[1]}/"
    print(f"{APP_NAME} v{VERSION}")
    print(f"已啟動：{url}")
    print("檔案只在本機轉換，不會上傳。關閉此視窗（或按 Ctrl+C）即停止。\n", flush=True)
    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
