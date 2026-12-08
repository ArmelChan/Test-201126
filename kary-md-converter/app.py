"""DocuMD 文件雙向轉檔（前稱 KARY Markdown 轉檔工具）：本機伺服器。

預設只監聽 127.0.0.1:8765（同一部電腦），瀏覽器開 http://localhost:8765。
檔案由瀏覽器直接交給本機程式，在記憶體內轉換；日誌不記錄檔名或內容。

用法：
  python app.py                      # 127.0.0.1:8765
  python app.py --port 8766          # 改用其他連接埠
  python app.py --no-browser         # 不自動開瀏覽器
  python app.py --host 0.0.0.0 --allow-host 192.168.1.20   # 可選 LAN 模式（見 README）
"""

from __future__ import annotations

import argparse
import atexit
import errno
import http.client
import json
import os
import signal
import sys
import threading
import time
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote

from errors import ConversionError

APP_NAME = "DocuMD 文件雙向轉檔"
VERSION = "2.1.0"
ROOT = Path(__file__).resolve().parent
STATIC = ROOT / "static"
FONTS = ROOT / "fonts"
RUN_DIR = ROOT / ".run"
DEFAULT_PORT = 8765
SOURCE_MAX = 50 * 1024 * 1024   # PDF / DOCX / XLSX
MD_MAX = 5 * 1024 * 1024        # Markdown

# ---------------------------------------------------------------------------
# Vercel：如以 kary-md-converter 作為 Vercel 專案 Root Directory 部署，Vercel 會直接載入本檔的 Handler，
# 不會執行 main()（所以本機的 Host 白名單是空的）。偵測到 VERCEL 環境變數時改用雲端規則：
#   - Host 只接受 VERCEL_URL、VERCEL_PROJECT_PRODUCTION_URL、VERCEL_BRANCH_URL 及 test-201126.vercel.app
#   - 介面顯示雲端提示（4.5 MB 上限、檔案經雲端處理）；上限改為 Vercel 的 4.5 MB
# 本機執行（沒有 VERCEL 環境變數）時，Host 驗證與以前完全相同。
# ---------------------------------------------------------------------------
ON_VERCEL = bool(os.environ.get("VERCEL"))
VERCEL_HOST_VARS = ("VERCEL_URL", "VERCEL_PROJECT_PRODUCTION_URL", "VERCEL_BRANCH_URL")
VERCEL_FIXED_HOSTS = ("test-201126.vercel.app",)
VERCEL_MAX = 4_500_000          # Vercel 函式請求上限 4.5 MB


def vercel_hosts(env=None) -> set[str]:
    """Vercel 部署可接受的主機名稱（小寫、不含 https:// 及路徑）。"""
    env = os.environ if env is None else env
    hosts = set()
    for raw in [*(env.get(k, "") for k in VERCEL_HOST_VARS), *VERCEL_FIXED_HOSTS]:
        name = raw.strip().lower().split("://", 1)[-1].split("/", 1)[0]
        if name:
            hosts.add(name)
    return hosts


def cloud_page(html: str) -> str:
    """雲端模式頁面：顯示雲端提示；不載入 7 MB 網頁字型（超出 Vercel 回應上限）。"""
    import re

    html = html.replace('<html lang="zh-HK">', '<html lang="zh-HK" data-mode="cloud">', 1)
    return re.sub(r"\s*@font-face \{[^}]*\}", "", html, count=1)

# 允許的轉換路徑（不做 PDF / DOCX / XLSX 之間直接互轉）
ROUTES = {".pdf": ["md"], ".docx": ["md"], ".xlsx": ["md"], ".md": ["pdf", "docx", "xlsx"], ".markdown": ["pdf", "docx", "xlsx"]}
LABEL = {"md": "Markdown", "pdf": "PDF", "docx": "Word", "xlsx": "Excel"}

# 頁面只可連回本機伺服器；不載入任何外部腳本、樣式、字型或圖片
CSP = (
    "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
    "font-src 'self'; connect-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'none'; "
    "frame-ancestors 'none'"
)


# ---------------------------------------------------------------------------
# 依賴檢查：缺少時伺服器照常啟動，介面停用相關格式並說明原因
# ---------------------------------------------------------------------------

def capabilities() -> dict[str, dict]:
    caps: dict[str, dict] = {}
    try:
        import converter  # noqa: F401

        caps["md"] = {"ok": True}
    except Exception as exc:
        caps["md"] = {"ok": False, "reason": f"缺少 MarkItDown 相關套件（{type(exc).__name__}: {exc}），請重新安裝依賴。"}

    pandoc_reason = None
    try:
        import md_export

        md_export.pandoc_path()
    except ConversionError as exc:
        pandoc_reason = exc.message
    except Exception as exc:
        pandoc_reason = f"缺少 Markdown 匯出套件（{type(exc).__name__}: {exc}），請重新安裝依賴。"

    def need(modules: list[str]) -> str | None:
        for m in modules:
            try:
                __import__(m)
            except Exception:
                return f"缺少 Python 套件「{m}」，請刪除 .venv 後重新執行啟動檔。"
        return None

    for target, modules in {"docx": ["docx"], "xlsx": ["openpyxl"], "pdf": ["reportlab"]}.items():
        reason = pandoc_reason or need(modules)
        if not reason and target == "pdf":
            import md_pdf

            ok, msg = md_pdf.font_status()
            reason = None if ok else msg
        caps[target] = {"ok": reason is None, **({"reason": reason} if reason else {})}
    return caps


def convert(data: bytes, filename: str, target: str) -> dict:
    ext = Path(filename).suffix.lower()
    if ext not in ROUTES:
        raise ConversionError("UNSUPPORTED", f"不支援「{ext or '無副檔名'}」。只接受 PDF、DOCX、XLSX 或 Markdown（.md）。", 415)
    if target not in ROUTES[ext]:
        allowed = "、".join(LABEL[t] for t in ROUTES[ext])
        raise ConversionError("BAD_TARGET", f"{ext[1:].upper()} 只可以轉成 {allowed}（不做 PDF、DOCX、XLSX 之間直接互轉）。", 400)
    cap = capabilities()[target]
    if not cap["ok"]:
        raise ConversionError("MISSING_DEPENDENCY", cap["reason"], 500)

    if target == "md":
        import converter

        result = converter.convert_file(data, filename)
        return {"target": "md", **result.to_dict()}
    import md_export

    result = md_export.export_markdown(data, filename, target)
    return {"target": target, **result.to_dict()}


# ---------------------------------------------------------------------------
# HTTP
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    server_version = "KARY-MD/" + VERSION
    sys_version = ""
    allowed_hosts: set[str] = set()
    cloud: bool = ON_VERCEL

    def _host(self) -> str:
        return self.headers.get("Host", "").strip().lower()

    def _allowed_host(self) -> bool:
        """只接受預期的 Host（防止其他網站經 DNS rebinding 呼叫本機服務）。"""
        if self.cloud:   # Vercel 代理可能把原本網址放在 X-Forwarded-Host
            allowed = vercel_hosts()
            names = [self._host(), self.headers.get("X-Forwarded-Host", "").strip().lower()]
            return any(n and n.split(":", 1)[0] in allowed for n in names)
        return self._host() in self.allowed_hosts

    def _origin_ok(self, origin: str) -> bool:
        if self.cloud:   # 雲端：https://<白名單主機>（http 只限 localhost，供本機模擬 Vercel 測試）
            scheme, _, host = origin.partition("://")
            name = host.split(":", 1)[0]          # 與 Host 檢查一致：只比較主機名稱
            return name in vercel_hosts() and (scheme == "https" or (scheme == "http" and name in ("localhost", "127.0.0.1")))
        return origin == f"http://{self._host()}"

    def _send(self, status: int, body: bytes, content_type: str, cache: str = "no-store") -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", cache)
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", CSP)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, status: int, payload: dict) -> None:
        self._send(status, json.dumps(payload, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _error(self, status: int, code: str, message: str) -> None:
        self._json(status, {"ok": False, "code": code, "message": message})

    def log_message(self, fmt: str, *args) -> None:  # 不記錄請求（避免網址或檔名入日誌）
        pass

    def do_GET(self) -> None:
        if not self._allowed_host():
            return self._error(HTTPStatus.FORBIDDEN, "FORBIDDEN", "不接受此主機名稱的連線。")
        path = self.path.split("?", 1)[0]
        if path in ("/", "/index.html"):
            page = (STATIC / "index.html").read_bytes()
            if self.cloud:
                page = cloud_page(page.decode("utf-8")).encode("utf-8")
            return self._send(HTTPStatus.OK, page, "text/html; charset=utf-8")
        if path == "/fonts/NotoSansHK-Regular.ttf" and not self.cloud:
            font = FONTS / "NotoSansHK-Regular.ttf"
            if font.exists():
                return self._send(HTTPStatus.OK, font.read_bytes(), "font/ttf", "max-age=86400")
        if path == "/api/health":
            return self._json(HTTPStatus.OK, {
                "ok": True, "app": APP_NAME, "version": VERSION, "routes": ROUTES, "capabilities": capabilities(),
                **({"mode": "cloud", "limits": {"source_mb": 4.5, "md_mb": 4.5, "max_bytes": VERCEL_MAX}} if self.cloud else
                   {"limits": {"source_mb": SOURCE_MAX // 1048576, "md_mb": MD_MAX // 1048576}}),
            })
        self._error(HTTPStatus.NOT_FOUND, "NOT_FOUND", "找不到頁面。")

    def do_POST(self) -> None:
        if not self._allowed_host():
            return self._error(HTTPStatus.FORBIDDEN, "FORBIDDEN", "不接受此主機名稱的連線。")
        if self.path != "/api/convert":
            return self._error(HTTPStatus.NOT_FOUND, "NOT_FOUND", "找不到頁面。")
        origin = self.headers.get("Origin")
        if origin and not self._origin_ok(origin.lower()):
            return self._error(HTTPStatus.FORBIDDEN, "FORBIDDEN", "只接受本工具頁面發出的請求。")
        filename = unquote(self.headers.get("X-Filename", ""))
        target = self.headers.get("X-Target", "").lower()
        if not filename or target not in LABEL:
            return self._error(HTTPStatus.BAD_REQUEST, "BAD_REQUEST", "請求缺少檔案名稱或輸出格式。")
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            return self._error(HTTPStatus.LENGTH_REQUIRED, "LENGTH_REQUIRED", "請求缺少檔案大小。")
        limit = MD_MAX if Path(filename).suffix.lower() in (".md", ".markdown") else SOURCE_MAX
        if self.cloud:
            limit = VERCEL_MAX
        if length > limit:
            self.close_connection = True
            label = "雲端版 4.5" if self.cloud else str(limit // 1048576)
            return self._error(HTTPStatus.REQUEST_ENTITY_TOO_LARGE, "TOO_LARGE", f"檔案超過 {label} MB 上限，未有轉換。")
        data = self.rfile.read(length)
        route = f"{Path(filename).suffix.lower()[1:].upper()} → {LABEL[target]}"
        started = time.monotonic()
        try:
            payload = convert(data, filename, target)
        except ConversionError as exc:
            _log(f"✗ {route}：{exc.code}")
            return self._error(exc.http_status, exc.code, exc.message)
        except Exception as exc:  # 未預期錯誤：照樣回覆，不令伺服器停止；不記錄內容
            _log(f"✗ {route}：{type(exc).__name__}")
            return self._error(HTTPStatus.INTERNAL_SERVER_ERROR, "INTERNAL", f"轉換時發生錯誤（{type(exc).__name__}）。")
        _log(f"✓ {route}（{len(data):,} bytes，{time.monotonic() - started:.1f} 秒）")
        self._json(HTTPStatus.OK, {"ok": True, **payload})


def _log(line: str) -> None:
    print(f"  {time.strftime('%H:%M:%S')} {line}", flush=True)


class LocalServer(ThreadingHTTPServer):
    daemon_threads = True
    # Windows 的 SO_REUSEADDR 容許兩個程式同時佔用同一連接埠，所以 Windows 上關閉
    allow_reuse_address = os.name != "nt"


def make_server(host: str, port: int, extra_hosts: list[str] | None = None) -> LocalServer:
    httpd = LocalServer((host, port), Handler)
    real_port = httpd.server_address[1]
    names = {"localhost", "127.0.0.1", *[h.lower() for h in (extra_hosts or [])]}
    Handler.allowed_hosts = {f"{n}:{real_port}" for n in names}
    return httpd


def _existing_instance(port: int) -> bool:
    try:
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=2)
        conn.request("GET", "/api/health", headers={"Host": f"127.0.0.1:{port}"})
        body = json.loads(conn.getresponse().read())
        conn.close()
        return body.get("app") == APP_NAME
    except Exception:
        return False


def _port_busy_message(port: int) -> str:
    alt = port + 1
    return (
        f"\n✗ 連接埠 {port} 已被其他程式佔用，工具未啟動。\n"
        f"  請改用其他連接埠，例如 {alt}：\n"
        f"    Windows：     Start-Windows.bat --port {alt}\n"
        f"    macOS／Linux：./start.sh --port {alt}\n"
        f"  然後在瀏覽器開啟 http://localhost:{alt}\n"
    )


def _pid_file(port: int) -> Path:
    return RUN_DIR / f"kary-{port}.pid"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="連接埠（預設 8765）")
    parser.add_argument("--host", default="127.0.0.1", help="監聽位址（預設 127.0.0.1，只限本機）")
    parser.add_argument("--allow-host", action="append", default=[], metavar="名稱或IP",
                        help="LAN 模式：其他裝置用來連入的本機內網 IP 或名稱（可重覆）")
    parser.add_argument("--no-browser", action="store_true", help="啟動後不自動開啟瀏覽器")
    args = parser.parse_args(argv)

    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")  # Windows 舊式主控台亦可顯示中文
        except Exception:
            pass

    lan = args.host not in ("127.0.0.1", "localhost")
    if lan and not args.allow_host:
        print("✗ LAN 模式需要指定 --allow-host <本機內網 IP>，例如 --allow-host 192.168.1.20。詳見 README。")
        return 2
    url = f"http://localhost:{args.port}"
    try:
        httpd = make_server(args.host, args.port, args.allow_host)
    except OSError as exc:
        if exc.errno in (errno.EADDRINUSE, getattr(errno, "WSAEADDRINUSE", -1), errno.EACCES) or getattr(exc, "winerror", 0) in (10048, 10013):
            if _existing_instance(args.port):
                print(f"{APP_NAME} 已在運行：{url}（沒有再啟動第二個）")
                if not args.no_browser:
                    webbrowser.open(url)
                return 0
            print(_port_busy_message(args.port))
            return 2
        raise

    RUN_DIR.mkdir(exist_ok=True)
    pid_file = _pid_file(args.port)
    pid_file.write_text(str(os.getpid()), encoding="ascii")
    atexit.register(lambda: pid_file.unlink(missing_ok=True))

    print(f"{APP_NAME} v{VERSION}")
    print(f"已啟動：{url}")
    if lan:
        print("⚠ LAN 模式：同一網絡內可連到此電腦的裝置都可以使用此工具；檔案經網絡以未加密 HTTP 傳送。")
        for h in args.allow_host:
            print(f"  其他裝置可試：http://{h}:{args.port}")
    else:
        print("只限本機使用；檔案不會離開這部電腦。")
    missing = {k: v["reason"] for k, v in capabilities().items() if not v["ok"]}
    for target, reason in missing.items():
        print(f"⚠ {LABEL[target]} 暫不可用：{reason}")
    print("停止：關閉此視窗，或按 Ctrl+C。\n", flush=True)
    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()

    def _terminate(*_):  # stop.sh 送來 SIGTERM：與 Ctrl+C 一樣正常收尾
        raise KeyboardInterrupt

    if hasattr(signal, "SIGTERM"):
        signal.signal(signal.SIGTERM, _terminate)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。")
    finally:
        httpd.server_close()
        pid_file.unlink(missing_ok=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
