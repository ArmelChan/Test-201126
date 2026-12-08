"""本機伺服器測試：預設只聽 127.0.0.1、轉換路徑限制、依賴缺失提示、日誌不含內容、可選 LAN 模式。"""

from __future__ import annotations

import base64
import contextlib
import http.client
import json
import socket
import threading
from pathlib import Path
from urllib.parse import quote

import pytest

import app
import md_pdf

FIX = Path(__file__).parent / "fixtures"


@contextlib.contextmanager
def running(host="127.0.0.1", extra_hosts=None):
    httpd = app.make_server(host, 0, extra_hosts)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    try:
        yield httpd
    finally:
        httpd.shutdown()
        httpd.server_close()


@pytest.fixture(scope="module")
def server():
    with running() as httpd:
        yield httpd


def request(server, method, path, body=None, headers=None, host=None, connect="127.0.0.1"):
    port = server.server_address[1]
    conn = http.client.HTTPConnection(connect, port, timeout=120)
    conn.request(method, path, body=body, headers={"Host": host or f"localhost:{port}", **(headers or {})})
    res = conn.getresponse()
    data = res.read()
    conn.close()
    return res, data


def convert(server, name, target, data=None, **kw):
    data = (FIX / name).read_bytes() if data is None else data
    headers = {"X-Filename": quote(name), "X-Target": target, "Content-Type": "application/octet-stream",
               **kw.pop("headers", {})}
    res, body = request(server, "POST", "/api/convert", data, headers, **kw)
    return res, json.loads(body)


def test_default_binds_loopback_only():
    assert app.DEFAULT_PORT == 8765
    with running() as httpd:
        assert httpd.server_address[0] == "127.0.0.1"


def test_index_page_is_self_contained(server):
    res, body = request(server, "GET", "/")
    html = body.decode("utf-8")
    assert res.status == 200 and "<title>DocuMD 文件雙向轉檔</title>" in html and "<h1>DocuMD 文件雙向轉檔</h1>" in html
    assert "KARY" not in html                                        # 品牌已統一為 DocuMD
    csp = res.getheader("Content-Security-Policy")
    assert "default-src 'none'" in csp and "connect-src 'self'" in csp and "font-src 'self'" in csp
    assert b"http://" not in body and b"https://" not in body  # 不引用任何外部資源 / CDN
    assert "雙向轉檔不等於無損還原".encode() in body
    res, font = request(server, "GET", "/fonts/NotoSansHK-Regular.ttf")
    assert res.status == 200 and len(font) > 1_000_000


def test_page_accepts_md_from_any_picker_and_has_paste_mode(server):
    html = request(server, "GET", "/")[1].decode("utf-8")
    accept = html.split('id="file" accept="', 1)[1].split('"', 1)[0].split(",")
    for item in [".md", ".markdown", "text/markdown", "text/plain", ".pdf", ".docx", ".xlsx"]:
        assert item in accept, item                                  # 手機選檔器不會把 .md 灰掉
    assert 'id="pasteText"' in html and "貼上 Markdown</button>" in html


def test_health_lists_routes_and_capabilities(server):
    res, body = request(server, "GET", "/api/health")
    h = json.loads(body)
    assert h["app"] == "DocuMD 文件雙向轉檔" == app.APP_NAME
    assert h["routes"][".md"] == ["pdf", "docx", "xlsx"] and h["routes"][".pdf"] == ["md"]
    assert all(c["ok"] for c in h["capabilities"].values())


@pytest.mark.parametrize("name,target", [("繁中報告.pdf", "docx"), ("門市推廣表.docx", "pdf"),
                                         ("銷售明細_多工作表.xlsx", "pdf"), ("兩個表格.md", "md")])
def test_only_six_routes_allowed(server, name, target):
    res, body = convert(server, name, target)
    assert res.status == 400 and body["code"] == "BAD_TARGET"


def test_md_to_xlsx_over_http(server):
    res, body = convert(server, "兩個表格.md", "xlsx")
    assert res.status == 200 and body["ok"] and body["output_filename"] == "兩個表格.xlsx"
    assert base64.b64decode(body["file_b64"])[:2] == b"PK"
    assert body["stats"]["sheet_names"] == ["門市目標", "推廣員更表"]


def test_scanned_pdf_returns_no_text(server):
    res, body = convert(server, "掃描文件.pdf", "md")
    assert res.status == 422 and body["code"] == "NO_TEXT"
    assert "可能需要 OCR" in body["message"] and "markdown" not in body


def test_md_without_table_to_xlsx_is_refused(server):
    res, body = convert(server, "沒有表格.md", "xlsx")
    assert res.status == 422 and body["code"] == "NO_TABLE" and "file_b64" not in body


def _post_headers_only(server, name, target, length, host=None):
    """只送出標頭（宣稱的檔案大小），確認伺服器在讀取內容前已拒絕。"""
    port = server.server_address[1]
    with socket.create_connection(("127.0.0.1", port), timeout=30) as s:
        s.sendall((f"POST /api/convert HTTP/1.1\r\nHost: {host or f'localhost:{port}'}\r\nX-Filename: {quote(name)}\r\n"
                   f"X-Target: {target}\r\nContent-Length: {length}\r\n\r\n").encode())
        raw = b""
        while chunk := s.recv(65536):
            raw += chunk
    head, _, body = raw.partition(b"\r\n\r\n")
    return int(head.split()[1]), json.loads(body)


def test_size_limits(server):
    status, body = _post_headers_only(server, "大.md", "pdf", app.MD_MAX + 1)
    assert status == 413 and body["code"] == "TOO_LARGE" and "5 MB" in body["message"]
    status, body = _post_headers_only(server, "大.pdf", "md", app.SOURCE_MAX + 1)
    assert status == 413 and body["code"] == "TOO_LARGE" and "50 MB" in body["message"]


def test_missing_font_is_reported_not_faked(server, monkeypatch):
    monkeypatch.setattr(md_pdf, "FONT_FILES", {"KaryHK": Path("/nonexistent/NotoSansHK-Regular.ttf"),
                                               "KaryHK-Bold": Path("/nonexistent/NotoSansHK-Bold.ttf")})
    _, health = request(server, "GET", "/api/health")
    assert json.loads(health)["capabilities"]["pdf"]["ok"] is False
    res, body = convert(server, "兩個表格.md", "pdf")
    assert res.status == 500 and body["code"] == "MISSING_DEPENDENCY" and "字型" in body["message"]
    assert "file_b64" not in body


def test_missing_pandoc_is_reported(server, monkeypatch):
    import pypandoc

    monkeypatch.setattr(pypandoc, "get_pandoc_path", lambda: (_ for _ in ()).throw(OSError("no pandoc")))
    res, body = convert(server, "兩個表格.md", "docx")
    assert res.status == 500 and "Pandoc" in body["message"] and "file_b64" not in body


def test_unsupported_and_foreign_requests(server):
    res, body = convert(server, "舊檔.xls", "md", data=b"abc")
    assert res.status == 415
    res, _ = convert(server, "兩個表格.md", "xlsx", host="evil.example:80")
    assert res.status == 403
    res, _ = convert(server, "兩個表格.md", "xlsx", headers={"Origin": "https://evil.example"})
    assert res.status == 403


def test_log_has_no_filenames_or_content(server, capsys):
    convert(server, "兩個表格.md", "pdf")
    convert(server, "掃描文件.pdf", "md")
    out = capsys.readouterr().out
    assert "MD → PDF" in out and "PDF → Markdown：NO_TEXT" in out
    for secret in ["兩個表格", "掃描文件", "沙田", "00123", "推廣"]:
        assert secret not in out


def _lan_ip() -> str | None:
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("192.0.2.1", 9))  # 不會真的發送封包，只用來查本機路由
        ip = s.getsockname()[0]
        return None if ip.startswith("127.") else ip
    except OSError:
        return None
    finally:
        s.close()


def test_optional_lan_mode_accepts_only_listed_host():
    ip = _lan_ip()
    if not ip:
        pytest.skip("此環境沒有非 loopback 的 IPv4 位址")
    with running("0.0.0.0", [ip]) as httpd:
        port = httpd.server_address[1]
        res, _ = request(httpd, "GET", "/api/health", host=f"{ip}:{port}", connect=ip)
        assert res.status == 200
        res, _ = request(httpd, "GET", "/api/health", host=f"converter.home.arpa:{port}", connect=ip)
        assert res.status == 403  # 未列明的名稱一律拒絕


def test_lan_mode_requires_explicit_host(capsys):
    assert app.main(["--host", "0.0.0.0", "--no-browser"]) == 2
    assert "--allow-host" in capsys.readouterr().out


def test_port_in_use_prints_instructions_and_does_not_switch(capsys):
    blocker = socket.socket()
    blocker.bind(("127.0.0.1", 0))
    blocker.listen()
    port = blocker.getsockname()[1]
    try:
        assert app.main(["--port", str(port), "--no-browser"]) == 2
    finally:
        blocker.close()
    out = capsys.readouterr().out
    assert f"連接埠 {port} 已被其他程式佔用" in out and f"--port {port + 1}" in out
    assert "已啟動" not in out


# ---------------------------------------------------------------- Vercel（以 kary-md-converter 作 Root Directory 部署）

VERCEL_ENV = {"VERCEL": "1", "VERCEL_URL": "test-201126-abc123-armelchans-projects.vercel.app",
              "VERCEL_PROJECT_PRODUCTION_URL": "test-201126.vercel.app",
              "VERCEL_BRANCH_URL": "test-201126-git-main-armelchans-projects.vercel.app"}


@pytest.fixture()
def vercel_server(monkeypatch):
    for k, v in VERCEL_ENV.items():
        monkeypatch.setenv(k, v)
    monkeypatch.setattr(app.Handler, "cloud", True)
    with running() as httpd:
        yield httpd


def test_vercel_hosts_from_env():
    hosts = app.vercel_hosts({"VERCEL_URL": "https://Preview-1.vercel.app/", "VERCEL_BRANCH_URL": ""})
    assert hosts == {"preview-1.vercel.app", "test-201126.vercel.app"}


@pytest.mark.parametrize("host", [VERCEL_ENV["VERCEL_URL"], "test-201126.vercel.app",
                                  VERCEL_ENV["VERCEL_BRANCH_URL"], "TEST-201126.vercel.app"])
def test_vercel_accepts_deployment_hosts(vercel_server, host):
    res, body = request(vercel_server, "GET", "/", host=host)
    html = body.decode("utf-8")
    assert res.status == 200 and '<html lang="zh-HK" data-mode="cloud">' in html and "@font-face" not in html
    health = json.loads(request(vercel_server, "GET", "/api/health", host=host)[1])
    assert health["mode"] == "cloud" and health["limits"]["max_bytes"] == 4_500_000


def test_vercel_accepts_forwarded_host(vercel_server):
    res, _ = request(vercel_server, "GET", "/", host="internal-lambda", headers={"X-Forwarded-Host": "test-201126.vercel.app"})
    assert res.status == 200


@pytest.mark.parametrize("host", ["evil.example", "localhost", "test-201126.vercel.app.evil.example"])
def test_vercel_rejects_other_hosts(vercel_server, host):
    res, body = request(vercel_server, "GET", "/", host=host)
    assert res.status == 403 and json.loads(body)["code"] == "FORBIDDEN"


def test_vercel_convert_https_origin_and_limit(vercel_server):
    host = "test-201126.vercel.app"
    res, j = convert(vercel_server, "兩個表格.md", "xlsx", host=host, headers={"Origin": f"https://{host}"})
    assert res.status == 200 and j["ok"]
    res, j = convert(vercel_server, "兩個表格.md", "xlsx", host=host, headers={"Origin": "https://evil.example"})
    assert res.status == 403
    status, j = _post_headers_only(vercel_server, "大.pdf", "md", 4_500_001, host=host)
    assert status == 413 and j["code"] == "TOO_LARGE" and "4.5 MB" in j["message"]


def test_local_mode_host_check_unchanged(monkeypatch):
    for k, v in VERCEL_ENV.items():
        monkeypatch.setenv(k, v)                      # 環境變數存在，但本機模式（cloud=False）不受影響
    monkeypatch.setattr(app.Handler, "cloud", False)
    with running() as httpd:
        assert request(httpd, "GET", "/", host="test-201126.vercel.app")[0].status == 403
        res, body = request(httpd, "GET", "/")
        assert res.status == 200 and b'<html lang="zh-HK">' in body and b"@font-face" in body
        assert "mode" not in json.loads(request(httpd, "GET", "/api/health")[1])


def test_vercel_md_to_pdf_docx_xlsx_cjk_and_uppercase_ext(vercel_server):
    """雲端模式（Vercel 以 app.py 運行）：MD → PDF／Word／Excel，含繁中、表格、大寫副檔名及「貼上」檔名。"""
    import io

    import openpyxl
    import pdfplumber
    from docx import Document

    host = "test-201126.vercel.app"
    text = (FIX / "兩個表格.md").read_bytes()
    for name in ["報告.MD", "貼上內容.md", "Notes.Markdown"]:
        stem = name.rsplit(".", 1)[0]
        for target in ["pdf", "docx", "xlsx"]:
            res, j = convert(vercel_server, name, target, data=text, host=host, headers={"Origin": f"https://{host}"})
            assert res.status == 200 and j["ok"] and j["output_filename"] == f"{stem}.{target}", (name, target, j)
            assert not [w for w in j["warnings"] if "字型" in w or "方格" in w]   # 沒有缺字（方格）提示
            data = base64.b64decode(j["file_b64"])
            if target == "pdf":
                with pdfplumber.open(io.BytesIO(data)) as pdf:
                    assert "門市目標" in pdf.pages[0].extract_text()
                    assert all("NotoSansHK" in f or "KaryHK" in f for f in {c["fontname"] for c in pdf.pages[0].chars})
            elif target == "docx":
                assert len(Document(io.BytesIO(data)).tables) == 2
            else:
                ws = openpyxl.load_workbook(io.BytesIO(data))["門市目標"]
                assert ws["A2"].value == "00123" and ws["D2"].value == "=1+1" and ws["D2"].data_type == "s"


def test_vercel_no_table_prompt_and_no_file(vercel_server):
    host = "test-201126.vercel.app"
    res, j = convert(vercel_server, "沒有表格.md", "xlsx", host=host, headers={"Origin": f"https://{host}"})
    assert res.status == 422 and j["code"] == "NO_TABLE" and "沒有表格" in j["message"] and "file_b64" not in j


def test_vercel_origin_scheme(vercel_server, monkeypatch):
    host = "test-201126.vercel.app"
    res, _ = convert(vercel_server, "兩個表格.md", "xlsx", host=host, headers={"Origin": f"http://{host}"})
    assert res.status == 403                                          # 公開網址只接受 https 頁面
    port = vercel_server.server_address[1]
    monkeypatch.setenv("VERCEL_URL", "localhost")                     # 本機模擬 Vercel（e2e 用）：http://localhost 可用
    res, j = convert(vercel_server, "兩個表格.md", "xlsx", headers={"Origin": f"http://localhost:{port}"})
    assert res.status == 200 and j["ok"]
    res, _ = convert(vercel_server, "兩個表格.md", "xlsx", headers={"Origin": f"http://evil.example:{port}"})
    assert res.status == 403
