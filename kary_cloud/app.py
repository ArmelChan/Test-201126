"""DocuMD 文件雙向轉檔（前稱 KARY Markdown 轉檔）：Vercel 雲端版。

- 網頁：沿用 kary-md-converter/static/index.html（響應式介面），以 data-mode="cloud" 顯示雲端提示。
- 引擎：.claude/skills/kary-md-converter/scripts/kary_lite.py（pdfplumber、python-docx、openpyxl、reportlab），
  不需要 Pandoc／MarkItDown 等系統套件。規則與本機版相同：只有六條路徑。
- 上限：Vercel 函式請求及回應各 4.5 MB；檔案在記憶體內處理，不寫入磁碟、不記錄檔名或內容。
"""

from __future__ import annotations

import base64
import json
import re
import sys
from pathlib import Path
from urllib.parse import unquote, urlparse

from flask import Flask, Response, request

ROOT = Path(__file__).resolve().parents[1]
STATIC = ROOT / "kary-md-converter" / "static" / "index.html"
ENGINE = ROOT / ".claude" / "skills" / "kary-md-converter" / "scripts"
sys.path.insert(0, str(ENGINE))

import kary_lite  # noqa: E402

APP_NAME = "DocuMD 文件雙向轉檔"
MAX_BYTES = 4_500_000            # Vercel 函式請求上限 4.5 MB
MAX_RESPONSE = 4_400_000         # 回應亦限 4.5 MB（JSON + base64），預留標頭空間
ROUTES = kary_lite.ROUTES
LABEL = {"md": "Markdown", "pdf": "PDF", "docx": "Word", "xlsx": "Excel"}
MIME = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}
LEGACY = {
    ".doc": "舊版 Word（.doc）暫不支援，請在 Word「另存新檔」為 .docx 再轉換。",
    ".xls": "舊版 Excel（.xls）暫不支援，請在 Excel「另存新檔」為 .xlsx 再轉換。",
    ".xlsm": "含巨集的 Excel（.xlsm）暫不支援，請另存為 .xlsx 再轉換。",
}
STATUS = {"NO_TEXT": 200, "NO_TABLE": 200, "UNSUPPORTED": 415, "BAD_TARGET": 400, "EMPTY_FILE": 400, "TOO_LARGE": 413}
CSP = (
    "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
    "font-src 'self'; connect-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'none'; "
    "frame-ancestors 'none'"
)

app = Flask(__name__)


@app.after_request
def _headers(resp: Response) -> Response:
    resp.headers["Cache-Control"] = "no-store"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Referrer-Policy"] = "no-referrer"
    resp.headers["Content-Security-Policy"] = CSP
    return resp


def _json(status: int, payload: dict) -> Response:
    return Response(json.dumps(payload, ensure_ascii=False), status=status, mimetype="application/json")


def _error(status: int, code: str, message: str) -> Response:
    return _json(status, {"ok": False, "code": code, "message": message})


def page_html() -> str:
    html = STATIC.read_text(encoding="utf-8")
    html = html.replace('<html lang="zh-HK">', '<html lang="zh-HK" data-mode="cloud">', 1)
    # 雲端版不提供 7 MB 網頁字型（超出 Vercel 回應上限）；用裝置內建中文字型
    html = re.sub(r"\s*@font-face \{[^}]*\}", "", html, count=1)
    return html


def capabilities() -> dict:
    caps = {}
    for target, module in {"md": "pdfplumber", "docx": "docx", "xlsx": "openpyxl", "pdf": "reportlab"}.items():
        try:
            __import__(module)
            caps[target] = {"ok": True}
        except ImportError:
            caps[target] = {"ok": False, "reason": f"雲端環境缺少套件 {module}"}
    if caps["pdf"]["ok"] and not kary_lite.FONT_PATH.exists():
        caps["pdf"] = {"ok": False, "reason": "雲端環境缺少繁中字型檔"}
    return caps


@app.get("/")
@app.get("/index.html")
def index() -> Response:
    return Response(page_html(), mimetype="text/html")


@app.get("/api/health")
def health() -> Response:
    return _json(200, {
        "ok": True, "app": APP_NAME, "mode": "cloud", "routes": ROUTES, "capabilities": capabilities(),
        "limits": {"source_mb": 4.5, "md_mb": 4.5, "max_bytes": MAX_BYTES},
    })


@app.post("/api/convert")
def convert() -> Response:
    origin = request.headers.get("Origin")
    if origin and urlparse(origin).netloc.lower() != request.host.lower():   # 只比較主機（Vercel 前端是 https）
        return _error(403, "FORBIDDEN", "只接受本工具頁面發出的請求。")
    filename = unquote(request.headers.get("X-Filename", ""))
    target = request.headers.get("X-Target", "").lower()
    if not filename or target not in LABEL:
        return _error(400, "BAD_REQUEST", "請求缺少檔案名稱或輸出格式。")
    if (request.content_length or 0) > MAX_BYTES:
        return _error(413, "TOO_LARGE", "檔案超過雲端版 4.5 MB 上限，未有轉換。請改用本機版。")
    ext = Path(filename).suffix.lower()
    if ext not in ROUTES:
        return _error(415, "UNSUPPORTED", LEGACY.get(ext, f"不支援「{ext or '無副檔名'}」。只接受 PDF、DOCX、XLSX 或 Markdown（.md）。"))
    if target not in ROUTES[ext]:
        allowed = "、".join(LABEL[t] for t in ROUTES[ext])
        return _error(400, "BAD_TARGET", f"{ext[1:].upper()} 只可以轉成 {allowed}（不做 PDF、DOCX、XLSX 之間直接互轉）。")
    data = request.get_data(cache=False)
    if len(data) > MAX_BYTES:
        return _error(413, "TOO_LARGE", "檔案超過雲端版 4.5 MB 上限，未有轉換。請改用本機版。")
    try:
        r = kary_lite.convert(data, filename, target)
    except kary_lite.ConversionError as exc:
        return _error(STATUS.get(exc.code, 422), exc.code, exc.message)
    except Exception as exc:  # 不記錄檔名或內容
        return _error(500, "INTERNAL", f"轉換時發生錯誤（{type(exc).__name__}）。")
    if target == "md":
        text = r.data.decode("utf-8")
        payload = {"ok": True, "target": "md", "kind": ext[1:], "markdown": text, "output_filename": r.filename,
                   "warnings": r.warnings, "stats": {**r.stats, "characters": len(text)}}
    else:
        payload = {"ok": True, "target": target, "kind": target, "output_filename": r.filename, "mime": MIME[target],
                   "file_b64": base64.b64encode(r.data).decode("ascii"), "size": len(r.data),
                   "warnings": r.warnings, "stats": r.stats}
    body = json.dumps(payload, ensure_ascii=False)
    if len(body.encode("utf-8")) > MAX_RESPONSE:
        return _error(413, "OUTPUT_TOO_LARGE", "轉換結果超過雲端版 4.5 MB 回傳上限，未能下載。請改用本機版，或把檔案分拆後再轉。")
    return Response(body, status=200, mimetype="application/json")


@app.errorhandler(404)
def _not_found(_e) -> Response:
    return _error(404, "NOT_FOUND", "找不到頁面。")


@app.errorhandler(405)
def _bad_method(_e) -> Response:
    return _error(405, "METHOD_NOT_ALLOWED", "不支援此請求方法。")
