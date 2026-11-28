"""本機伺服器測試：只聽 127.0.0.1、拒絕外來 Host/Origin、回傳格式正確。"""

from __future__ import annotations

import http.client
import json
import threading
from pathlib import Path
from urllib.parse import quote

import pytest

import app

FIX = Path(__file__).parent / "fixtures"


@pytest.fixture(scope="module")
def server():
    httpd = app._bind(0)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    yield httpd
    httpd.shutdown()
    httpd.server_close()


def request(server, method, path, body=None, headers=None, host=None):
    port = server.server_address[1]
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=60)
    h = {"Host": host or f"127.0.0.1:{port}", **(headers or {})}
    conn.request(method, path, body=body, headers=h)
    res = conn.getresponse()
    data = res.read()
    conn.close()
    return res, data


def convert(server, name, data=None, **kw):
    data = (FIX / name).read_bytes() if data is None else data
    res, body = request(server, "POST", "/api/convert", data,
                        {"X-Filename": quote(name), "Content-Type": "application/octet-stream", **kw.pop("headers", {})}, **kw)
    return res, json.loads(body)


def test_binds_loopback_only(server):
    assert server.server_address[0] == "127.0.0.1"


def test_index_page_has_strict_csp(server):
    res, body = request(server, "GET", "/")
    assert res.status == 200 and "KARY Markdown 轉檔工具".encode() in body
    csp = res.getheader("Content-Security-Policy")
    assert "connect-src 'self'" in csp and "default-src 'none'" in csp
    assert b"http://" not in body and b"https://" not in body  # 頁面不引用任何外部資源


def test_convert_xlsx_returns_utf8_json(server):
    res, body = convert(server, "銷售明細_多工作表.xlsx")
    assert res.status == 200 and res.getheader("Content-Type") == "application/json; charset=utf-8"
    assert body["ok"] and body["output_filename"] == "銷售明細_多工作表.md"
    assert body["markdown"].startswith("## 銷售明細")


def test_scanned_pdf_returns_no_text(server):
    res, body = convert(server, "掃描文件.pdf")
    assert res.status == 422
    assert body == {"ok": False, "code": "NO_TEXT", "message": "未偵測到可抽取文字，可能需要 OCR"}


def test_unsupported_type(server):
    res, body = convert(server, "舊檔.xls", b"abc")
    assert res.status == 415 and body["code"] == "UNSUPPORTED"


def test_rejects_foreign_host(server):
    res, body = convert(server, "銷售明細_多工作表.xlsx", host="evil.example:80")
    assert res.status == 403


def test_rejects_foreign_origin(server):
    res, body = convert(server, "銷售明細_多工作表.xlsx", headers={"Origin": "https://evil.example"})
    assert res.status == 403


def test_too_large_is_rejected_before_reading(server, monkeypatch):
    monkeypatch.setattr(app.converter, "MAX_BYTES", 100)
    res, body = convert(server, "繁中報告.pdf")
    assert res.status == 413 and body["code"] == "TOO_LARGE"
