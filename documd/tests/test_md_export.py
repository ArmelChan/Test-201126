"""驗收測試：Markdown → PDF / DOCX / XLSX，以及錯誤處理、暫存檔、外部資源。

執行：.venv/bin/python -m pytest -q
"""

from __future__ import annotations

import http.server
import io
import re
import shutil
import subprocess
import tempfile
import threading
import zipfile
from pathlib import Path

import openpyxl
import pdfplumber
import pytest
from docx import Document

import md_export
import md_pdf
from errors import ConversionError
from md_export import export_markdown, safe_sheet_name

FIX = Path(__file__).parent / "fixtures"
MM = 72 / 25.4


def export(name: str, target: str):
    return export_markdown((FIX / name).read_bytes(), name, target)


def md(text: str, target: str, name: str = "測試.md"):
    return export_markdown(text.encode("utf-8"), name, target)


# ---------------------------------------------------------------- MD → PDF

def test_md_to_pdf_a4_with_embedded_hk_font():
    r = export("兩個表格.md", "pdf")
    assert r.output_filename == "兩個表格.pdf" and r.content.startswith(b"%PDF")
    assert r.stats["missing_glyphs"] == 0 and r.stats["tables"] == 2
    with pdfplumber.open(io.BytesIO(r.content)) as pdf:
        page = pdf.pages[0]
        assert (round(page.width), round(page.height)) == (595, 842)  # A4
        fonts = {c["fontname"] for p in pdf.pages for c in p.chars}
        text = re.sub(r"\s+", "", "".join(p.extract_text() for p in pdf.pages))  # 忽略自動換行
    assert fonts and all("NotoSansHK" in f for f in fonts)  # 全部字元用內嵌的繁中字型
    for phrase in ["十二月推廣計劃", "嘅、咗、啲、冇、㗎、噉、嚟", "沙田新城市廣場", "門市目標", "推廣員更表", "=1+1", "00123"]:
        assert phrase in text, phrase
    assert "�" not in text and "(cid:" not in text
    assert any("圖片" in w for w in r.warnings)  # 網上圖片沒有載入，並有提示


def test_md_to_pdf_long_wide_table_is_not_cut():
    src = (FIX / "長表格.md").read_text(encoding="utf-8")
    r = md(src, "pdf", "長表格.md")
    cells = [c.strip() for line in src.splitlines() if line.startswith("| ") for c in line.strip("|").split("|")]
    with pdfplumber.open(io.BytesIO(r.content)) as pdf:
        assert len(pdf.pages) >= 3
        right_edge = pdf.pages[0].width - 18 * MM + 0.5
        for page in pdf.pages:
            assert max(c["x1"] for c in page.chars) <= right_edge          # 沒有字超出版心
            assert max(ln["x1"] for ln in page.lines) <= right_edge        # 表格框線不超出版心
            assert min(c["x0"] for c in page.chars) >= 18 * MM - 0.5
            assert "淨銷售額" in page.extract_text()                          # 每頁重覆表頭
        flat = re.sub(r"\s+", "", "".join(p.extract_text() for p in pdf.pages))
    missing = [c for c in cells if c and re.sub(r"\s+", "", c) not in flat]
    assert missing == [] and len(cells) == 12 * 161


def test_md_to_pdf_reports_glyphs_outside_font():
    r = md("# 測試\n\n表情符號 😀 不在字型內。\n", "pdf")
    assert any("😀" in w and "方格" in w for w in r.warnings)


def test_md_to_pdf_raw_html_is_shown_not_executed():
    r = md("<script>alert(1)</script>\n\n文字\n", "pdf")
    with pdfplumber.open(io.BytesIO(r.content)) as pdf:
        assert "<script>alert(1)</script>" in pdf.pages[0].extract_text()
    assert any("HTML" in w for w in r.warnings)


# ---------------------------------------------------------------- MD → DOCX

def test_md_to_docx_editable_structure():
    r = export("兩個表格.md", "docx")
    doc = Document(io.BytesIO(r.content))
    styles = [(p.style.name, p.text) for p in doc.paragraphs]
    assert ("Heading 1", "十二月推廣計劃") in styles
    assert ("Heading 2", "門市目標") in styles and ("Heading 2", "推廣員更表") in styles
    numbered = [p.text for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
    assert "十二月一日：確認更表" in numbered and "推廣員：陳小姐" in numbered  # 清單（含巢狀）
    assert len(doc.tables) == 2
    assert [c.text for c in doc.tables[0].rows[1].cells] == ["00123", "沙田新城市廣場", "18,000", "=1+1", "週年慶"]
    assert [c.text for c in doc.tables[0].rows[3].cells][-1] == "A|B 組合"
    assert any("嘅、咗、啲" in p.text for p in doc.paragraphs)
    assert any("圖片" in w for w in r.warnings)


# ---------------------------------------------------------------- MD → XLSX

def test_md_to_xlsx_two_tables_text_cells():
    r = export("兩個表格.md", "xlsx")
    wb = openpyxl.load_workbook(io.BytesIO(r.content))
    assert wb.sheetnames == ["門市目標", "推廣員更表"]
    ws = wb["門市目標"]
    assert ws["A2"].value == "00123" and ws["A2"].data_type == "s"
    assert ws["D2"].value == "=1+1" and ws["D2"].data_type == "s"
    assert ws["D3"].value == "=SUM(A1:A3)" and ws["D4"].value == "+852 1234 5678"
    assert ws["E4"].value == "A|B 組合"
    assert [c.value for c in wb["推廣員更表"][3]] == ["2026-12-02", None, "未編更"]  # 空白格保持空白
    with zipfile.ZipFile(io.BytesIO(r.content)) as z:
        sheets = [z.read(n) for n in z.namelist() if n.startswith("xl/worksheets/sheet")]
    assert sheets and not any(b"<f>" in s or b"<f " in s for s in sheets)  # 沒有任何公式


@pytest.mark.skipif(not (shutil.which("soffice") or shutil.which("libreoffice")), reason="需要 LibreOffice")
def test_md_to_xlsx_formula_text_not_evaluated_by_spreadsheet_app(tmp_path):
    """用 LibreOffice 獨立開啟：=1+1 仍是文字（不是 2），00123 不變 123。"""
    out = tmp_path / "out.xlsx"
    out.write_bytes(export("兩個表格.md", "xlsx").content)
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    subprocess.run([exe, f"-env:UserInstallation=file://{tmp_path}/profile", "--headless", "--convert-to", "csv",
                    "--outdir", str(tmp_path), str(out)], check=True, capture_output=True, timeout=180)
    rows = (tmp_path / "out.csv").read_text(encoding="utf-8").splitlines()
    assert rows[1].startswith("00123,沙田新城市廣場,") and ",=1+1," in rows[1]


def test_md_to_xlsx_sheet_names_are_fixed():
    text = "\n\n".join([
        "| a |\n|---|\n| 1 |",                                     # 沒有標題 → Table_01
        "# [Q4] 銷售/退貨?", "| b |\n|---|\n| 2 |",                  # 不合法字元
        "# 門市", "| c |\n|---|\n| 3 |", "| d |\n|---|\n| 4 |",      # 同一標題下兩個表格 → 重覆
        "# " + "長" * 40, "| e |\n|---|\n| 5 |",                     # 超過 31 字元
        "# History", "| f |\n|---|\n| 6 |",                          # Excel 保留名稱
        "# 'Q1'", "| g |\n|---|\n| 7 |",                             # 首尾單引號
    ])
    r = md(text, "xlsx")
    assert r.stats["sheet_names"] == ["Table_01", "_Q4_ 銷售_退貨_", "門市", "門市 (2)", "長" * 31, "History_1", "Q1"]
    assert len(r.warnings) == 5


def test_safe_sheet_name_dedupe_keeps_31_chars():
    taken: set[str] = set()
    first, _ = safe_sheet_name("甲" * 31, "Table_01", taken)
    second, reason = safe_sheet_name("甲" * 31, "Table_02", taken)
    assert first != second and len(second) <= 31 and second.endswith("(2)") and "同名" in reason


def test_md_without_table_is_refused():
    with pytest.raises(ConversionError) as info:
        export("沒有表格.md", "xlsx")
    assert info.value.code == "NO_TABLE" and "沒有表格" in info.value.message


# ---------------------------------------------------------------- 錯誤處理

def test_missing_font_gives_error_and_no_file(monkeypatch):
    monkeypatch.setattr(md_pdf, "_cmap", None)
    monkeypatch.setattr(md_pdf, "FONT_FILES", {"DocuMDHK": Path("/nonexistent/a.ttf"), "DocuMDHK-Bold": Path("/nonexistent/b.ttf")})
    with pytest.raises(ConversionError) as info:
        export("兩個表格.md", "pdf")
    assert info.value.code == "MISSING_FONT" and "字型" in info.value.message


def test_missing_pandoc_gives_error(monkeypatch):
    import pypandoc

    monkeypatch.setattr(pypandoc, "get_pandoc_path", lambda: (_ for _ in ()).throw(OSError("missing")))
    for target in ("docx", "xlsx", "pdf"):
        with pytest.raises(ConversionError) as info:
            export("兩個表格.md", target)
        assert info.value.code == "MISSING_PANDOC"


@pytest.mark.parametrize("data,code", [
    (b"", "EMPTY_FILE"),
    (b"   \n\n", "EMPTY_FILE"),
    ("# 標題".encode("big5"), "BAD_ENCODING"),
    (b"\x00\x01binary", "BAD_FILE"),
])
def test_bad_markdown_input(data, code):
    with pytest.raises(ConversionError) as info:
        export_markdown(data, "x.md", "pdf")
    assert info.value.code == code


def test_md_too_large(monkeypatch):
    monkeypatch.setattr(md_export, "MAX_MD_BYTES", 10)
    with pytest.raises(ConversionError) as info:
        md("# 超過大小限制的 Markdown", "docx")
    assert info.value.code == "TOO_LARGE"


def test_utf8_bom_and_crlf_are_accepted():
    r = export_markdown("﻿| 編號 |\r\n|---|\r\n| 00123 |\r\n".encode("utf-8"), "bom.md", "xlsx")
    assert openpyxl.load_workbook(io.BytesIO(r.content))["Table_01"]["A2"].value == "00123"


# ---------------------------------------------------------------- 外部資源、暫存檔

def test_images_and_links_are_never_fetched():
    hits: list[str] = []

    class Spy(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            hits.append(self.path)
            self.send_response(200)
            self.end_headers()

        def log_message(self, *a):
            pass

    spy = http.server.HTTPServer(("127.0.0.1", 0), Spy)
    threading.Thread(target=spy.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{spy.server_address[1]}"
    text = f"# 外部資源\n\n![相片]({url}/photo.png)\n\n[連結]({url}/page)\n\n<img src=\"{url}/raw.png\">\n"
    try:
        for target in ("pdf", "docx"):
            md(text, target)
    finally:
        spy.shutdown()
    assert hits == []


def test_no_temp_files_left_behind(monkeypatch, tmp_path):
    scratch = tmp_path / "tmp"
    scratch.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(scratch))
    before = sorted(p.name for p in Path(md_export.ROOT).iterdir())
    for target in ("pdf", "docx", "xlsx"):
        export("兩個表格.md", target)
    import converter

    converter.convert_file((FIX / "繁中報告.pdf").read_bytes(), "繁中報告.pdf")
    assert list(scratch.iterdir()) == []
    assert sorted(p.name for p in Path(md_export.ROOT).iterdir()) == before  # 專案資料夾沒有多出檔案
