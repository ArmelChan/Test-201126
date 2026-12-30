"""Vercel 雲端版（documd_cloud）API 測試：六條路徑、4.5 MB 上限、雲端提示、錯誤處理。

執行：.venv/bin/python -m pytest -q tests/test_cloud.py（需要 flask）
"""

from __future__ import annotations

import base64
import io
import json
import sys
from pathlib import Path
from urllib.parse import quote

import openpyxl
import pytest

pytest.importorskip("flask")
REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO))
from documd_cloud.app import MAX_BYTES, app  # noqa: E402

FIX = Path(__file__).parent / "fixtures"


@pytest.fixture()
def client():
    return app.test_client()


def post(client, name: str, target: str, data: bytes | None = None, **headers):
    body = (FIX / name).read_bytes() if data is None else data
    return client.post("/api/convert", data=body, headers={"X-Filename": quote(name), "X-Target": target,
                                                           "Content-Type": "application/octet-stream", **headers})


def test_page_is_cloud_mode_with_notices(client):
    r = client.get("/")
    html = r.get_data(as_text=True)
    assert r.status_code == 200 and 'data-mode="cloud"' in html
    assert "檔案大小上限 4.5 MB" in html and "檔案會經雲端處理，請勿上傳機密資料" in html
    assert "@font-face" not in html                                  # 不載入 7 MB 字型
    assert "<title>DocuMD 文件雙向轉檔</title>" in html and "KA" "RY" not in html
    assert "default-src 'none'" in r.headers["Content-Security-Policy"]


def test_health(client):
    h = client.get("/api/health").get_json()
    assert h["mode"] == "cloud" and h["limits"]["max_bytes"] == MAX_BYTES == 4_500_000
    assert h["app"] == "DocuMD 文件雙向轉檔"
    assert all(c["ok"] for c in h["capabilities"].values())


@pytest.mark.parametrize("name,phrase", [("繁中報告.pdf", "屈臣氏門市推廣報告"),
                                         ("門市推廣表.docx", "| 沙田新城市廣場 | 陳小姐 | 2026-12-01 | 18,000 | 週年慶 |"),
                                         ("銷售明細_多工作表.xlsx", "## 門店清單")])
def test_sources_to_md(client, name, phrase):
    j = post(client, name, "md").get_json()
    assert j["ok"] and j["target"] == "md" and phrase in j["markdown"]


def test_scanned_pdf_and_no_table(client):
    j = post(client, "掃描文件.pdf", "md").get_json()
    assert not j["ok"] and j["code"] == "NO_TEXT" and "可能需要 OCR" in j["message"]
    j = post(client, "沒有表格.md", "xlsx").get_json()
    assert not j["ok"] and j["code"] == "NO_TABLE"


@pytest.mark.parametrize("target,magic", [("pdf", b"%PDF-"), ("docx", b"PK"), ("xlsx", b"PK")])
def test_md_to_files(client, target, magic):
    j = post(client, "兩個表格.md", target).get_json()
    data = base64.b64decode(j["file_b64"])
    assert j["ok"] and data.startswith(magic) and j["output_filename"] == f"兩個表格.{target}"
    if target == "xlsx":
        ws = openpyxl.load_workbook(io.BytesIO(data))["門市目標"]
        assert ws["A2"].value == "00123" and ws["D2"].value == "=1+1" and ws["D2"].data_type == "s"


def test_routes_enforced(client):
    assert post(client, "繁中報告.pdf", "docx").status_code == 400
    assert post(client, "x.xls", "md", data=b"x").status_code == 415


def test_size_limit(client):
    r = post(client, "big.md", "pdf", data=b"a" * (MAX_BYTES + 1))
    assert r.status_code == 413 and "4.5 MB" in r.get_json()["message"]


def test_cross_origin_rejected(client):
    assert post(client, "兩個表格.md", "xlsx", Origin="https://evil.example").status_code == 403
    assert post(client, "兩個表格.md", "xlsx", Origin="http://localhost").get_json()["ok"]


@pytest.mark.parametrize("name", ["報告.MD", "貼上內容.md", "Notes.Markdown"])
def test_md_uppercase_and_pasted_names(client, name):
    stem = name.rsplit(".", 1)[0]
    for target in ["pdf", "docx", "xlsx"]:
        j = post(client, name, target, data=(FIX / "兩個表格.md").read_bytes()).get_json()
        assert j["ok"] and j["output_filename"] == f"{stem}.{target}", (name, target, j)
