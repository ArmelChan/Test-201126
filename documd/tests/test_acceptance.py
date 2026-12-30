"""驗收測試：四類驗收檔 + 邊界情況 + 確認轉檔期間沒有對外連線。

執行：.venv/bin/python -m pytest -q
"""

from __future__ import annotations

import datetime as dt
import io
import socket
from pathlib import Path

import openpyxl
import pytest

import converter
from converter import NO_TEXT_MESSAGE, ConversionError, convert_file

FIX = Path(__file__).parent / "fixtures"


def run(name: str):
    return convert_file((FIX / name).read_bytes(), name)


def sections(markdown: str) -> dict[str, str]:
    """把 XLSX 輸出按「## 工作表」切開。"""
    out: dict[str, str] = {}
    for block in markdown.split("## ")[1:]:
        title, _, body = block.partition("\n")
        out[title] = body.strip()
    return out


# ---------------------------------------------------------------- 驗收 1：繁中 PDF

def test_traditional_chinese_pdf():
    r = run("繁中報告.pdf")
    md = r.markdown
    assert r.kind == "pdf" and r.output_filename == "繁中報告.md"
    assert r.stats["pages"] == 2
    assert r.warnings == []
    for phrase in ["屈臣氏門市推廣報告", "港幣（HK$）", "沙田新城市廣場店本月淨銷售額較上月上升百分之十二",
                   "松本清旺角店的聯合推廣檔期", "滿三百元減三十元"]:
        assert phrase in md, phrase
    assert md.index("屈臣氏門市推廣報告") < md.index("本報告整理") < md.index("第二頁：松本清合作檔期")
    assert "\x0c" not in md and "(cid:" not in md
    md.encode("utf-8")  # 可完整編碼為 UTF-8


# ---------------------------------------------------------------- 驗收 2：帶表格 DOCX

def test_docx_with_table():
    r = run("門市推廣表.docx")
    md = r.markdown
    assert md.startswith("# 推廣員排班及門市目標")
    assert "| 門市 | 推廣員 | 日期 | 目標銷售額 (HK$) | 備註 |" in md
    assert "| 沙田新城市廣場 | 陳小姐 | 2026-12-01 | 18,000 | 週年慶 |" in md
    assert "| 荃灣廣場 |  | 2026-12-02 | 12,500 |  |" in md          # 空白格保持空白
    assert md.count("合計（三間門市）") == 1 and md.count("40,300") == 1  # 合併儲存格不重覆
    assert md.rstrip().endswith("如需調更，請於 WhatsApp 群組通知。")


# ---------------------------------------------------------------- 驗收 3：多工作表 XLSX

def test_multisheet_xlsx_sections_and_values():
    r = run("銷售明細_多工作表.xlsx")
    md = r.markdown
    s = sections(md)
    assert list(s) == ["銷售明細", "門店清單", "空白表"]  # 按工作表分段、順序與名稱保留
    assert r.stats["sheets"] == 3

    for artefact in ["NaN", "nan", "Unnamed", "數量.1", "12.0", "920.0", "00:00:00", "None"]:
        assert artefact not in md, artefact

    assert s["銷售明細"].splitlines() == [
        "| 日期 | 門市 | SKU | 件數 | 淨銷售額 | 備註 |",
        "| --- | --- | --- | --- | --- | --- |",
        "| 2026-11-02 | 沙田 | WT-1001 | 12 | 1580.5 | 推廣期 |",
        "| 2026-11-02 | 荃灣 | WT-1001 |  | 0 | 缺貨 |",
        "| 2026-11-03 | 將軍澳 | MK-2002 | 7 | 920 |  |",
        "|  |  |  |  |  |  |",
        "| 2026-11-04 | 旺角 | MK-2002 | 3 |  | 待補數 |",
        "| 合計 |  |  | 22 | 2500.5 |  |",
    ]
    assert s["門店清單"].splitlines() == [
        "| 門店編號 |  | 數量 | 數量 |",
        "| --- | --- | --- | --- |",
        "| S001 | 沙田新城市廣場 | 10 | 12 |",
        "| S002 | 荃灣廣場 |  | 8 |",
    ]
    assert s["空白表"] == ""  # 不補造任何內容
    assert any("空白表" in w and "沒有資料" in w for w in r.warnings)


# ---------------------------------------------------------------- 驗收 4：掃描 PDF

def test_scanned_pdf_is_rejected_with_ocr_message():
    with pytest.raises(ConversionError) as info:
        run("掃描文件.pdf")
    assert info.value.code == "NO_TEXT"
    assert info.value.message == "未偵測到可抽取文字，可能需要 OCR"


def test_partially_scanned_pdf_flags_missing_pages():
    r = run("混合_部分掃描.pdf")
    assert "月結對數摘要" in r.markdown
    assert r.warnings == [f"第 2 頁（共 2 頁）{NO_TEXT_MESSAGE}；這些頁的內容沒有包括在輸出內。"]


# ---------------------------------------------------------------- XLSX 邊界情況

def _xlsx(build) -> bytes:
    wb = openpyxl.Workbook()
    build(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_xlsx_keeps_literal_text_and_escapes_pipes():
    def build(wb):
        ws = wb.active
        ws.title = "報表"
        ws["C3"] = "項目"          # 表格由 C3 開始：上方及左方整行整欄空白不輸出
        ws["D3"] = "狀態"
        ws["C4"] = "A|B 組合"
        ws["D4"] = "N/A"
        ws["C5"] = "NULL"
        ws["D5"] = True
        ws["C6"] = dt.time(9, 30)
        ws["D6"] = dt.datetime(2026, 11, 28, 14, 5)
        ws["C7"] = "第一行\n第二行"
        h = wb.create_sheet("隱藏對照表")
        h["A1"] = "代碼"
        h.sheet_state = "hidden"

    r = convert_file(_xlsx(build), "邊界.xlsx")
    s = sections(r.markdown)
    assert s["報表"].splitlines() == [
        "| 項目 | 狀態 |",
        "| --- | --- |",
        "| A\\|B 組合 | N/A |",
        "| NULL | TRUE |",
        "| 09:30:00 | 2026-11-28 14:05:00 |",
        "| 第一行 第二行 |  |",
    ]
    assert any("隱藏對照表" in w and "隱藏" in w for w in r.warnings)


def test_xlsx_uncached_formula_is_left_blank_and_flagged():
    r = run("公式未重算.xlsx")
    assert "| 合計 |  |  |  |  |  |" in r.markdown  # 不自行計算、不補數
    assert any("D7、E7" in w and "沒有已計算數值" in w for w in r.warnings)


def test_xlsx_all_sheets_empty_still_lists_sheet_names():
    r = convert_file(_xlsx(lambda wb: wb.create_sheet("第二頁")), "空.xlsx")
    assert r.markdown == "## Sheet\n\n## 第二頁\n"


def test_codes_with_underscores_are_not_backslash_escaped():
    def build(wb):
        ws = wb.active
        ws.append(["SKU", "備註"])
        ws.append(["WT_1001", "5*3"])
    md = convert_file(_xlsx(build), "sku.xlsx").markdown
    assert "| WT_1001 | 5\\*3 |" in md

    from docx import Document  # requirements-dev.txt
    doc = Document()
    doc.add_paragraph("貨號 WT_1001_HK")
    buf = io.BytesIO()
    doc.save(buf)
    assert "貨號 WT_1001_HK" in convert_file(buf.getvalue(), "sku.docx").markdown


# ---------------------------------------------------------------- PDF 字元正規化

def test_kangxi_radicals_are_normalised_and_reported():
    data = (FIX / "繁中報告.pdf").read_bytes()
    result = converter.ConversionResult(markdown="", output_filename="x.md", kind="pdf")
    out = converter._postprocess_pdf("總⾦額：HK$100", data, result)
    assert out == "總金額：HK$100"
    assert any("康熙部首" in w for w in result.warnings)


def test_undecodable_cid_text_only_counts_as_no_text():
    data = (FIX / "繁中報告.pdf").read_bytes()
    result = converter.ConversionResult(markdown="", output_filename="x.md", kind="pdf")
    with pytest.raises(ConversionError) as info:
        converter._postprocess_pdf("(cid:12)(cid:34)\n(cid:56)", data, result)
    assert info.value.message == NO_TEXT_MESSAGE


# ---------------------------------------------------------------- 錯誤處理

@pytest.mark.parametrize(
    "name,data,code",
    [
        ("舊檔.doc", b"x", "UNSUPPORTED"),
        ("舊檔.xls", b"x", "UNSUPPORTED"),
        ("圖片.png", b"x", "UNSUPPORTED"),
        ("空.pdf", b"", "EMPTY_FILE"),
        ("假.pdf", b"hello", "BAD_FILE"),
        ("加密.xlsx", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 512, "ENCRYPTED_OR_LEGACY"),
        ("壞.docx", b"PK\x03\x04broken", "BAD_FILE"),
    ],
)
def test_rejections(name, data, code):
    with pytest.raises(ConversionError) as info:
        convert_file(data, name)
    assert info.value.code == code


def test_extension_mismatch_is_explained():
    with pytest.raises(ConversionError) as info:
        convert_file((FIX / "銷售明細_多工作表.xlsx").read_bytes(), "其實是Excel.docx")
    assert "Excel" in info.value.message


def test_password_protected_pdf():
    with pytest.raises(ConversionError) as info:
        run("加密_密碼1234.pdf")
    assert info.value.code == "ENCRYPTED"


def test_too_large(monkeypatch):
    monkeypatch.setattr(converter, "MAX_BYTES", 10)
    with pytest.raises(ConversionError) as info:
        convert_file(b"%PDF-" + b"0" * 20, "大.pdf")
    assert info.value.code == "TOO_LARGE"


# ---------------------------------------------------------------- 不依賴外部網絡

def test_conversion_makes_no_network_connections(monkeypatch):
    attempts: list = []

    def guard(original):
        def wrapper(self, address, *a, **k):
            host = address[0] if isinstance(address, tuple) else address
            if host not in ("127.0.0.1", "::1", "localhost"):
                attempts.append(address)
                raise OSError("network blocked by test")
            return original(self, address, *a, **k)
        return wrapper

    monkeypatch.setattr(socket.socket, "connect", guard(socket.socket.connect))
    monkeypatch.setattr(socket.socket, "connect_ex", guard(socket.socket.connect_ex))
    monkeypatch.setattr(socket, "getaddrinfo", lambda *a, **k: attempts.append(a) or (_ for _ in ()).throw(OSError("dns blocked")))

    for name in ["繁中報告.pdf", "門市推廣表.docx", "銷售明細_多工作表.xlsx", "混合_部分掃描.pdf"]:
        assert run(name).markdown
    with pytest.raises(ConversionError):
        run("掃描文件.pdf")
    assert attempts == []
