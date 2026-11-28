"""KARY Markdown 轉檔核心。

轉換本身全部交給 Microsoft MarkItDown 的內建轉換器：
  PDF  -> markitdown PdfConverter（pdfplumber / pdfminer.six）
  DOCX -> markitdown DocxConverter（mammoth）
  XLSX -> markitdown XlsxConverter（pandas + openpyxl），只替換「表格渲染」一步，
          令空白儲存格保持空白，不出現 NaN、Unnamed: 1、數量.1、12.0 等補造內容。

本模組只負責：檔案類型檢查、轉換後的驗證（例如 PDF 無文字層）及提示。
全程在記憶體內處理，不寫暫存檔，不連接任何網絡服務。
"""

from __future__ import annotations

import datetime as dt
import html
import io
import re
import threading
import unicodedata
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import PurePath
from typing import Any, BinaryIO

import openpyxl
import pandas as pd
import pdfplumber
from markitdown import MarkItDown, StreamInfo
from markitdown._exceptions import FileConversionException
from markitdown.converters import DocxConverter, PdfConverter, XlsxConverter
from markitdown.converters._xlsx_converter import _repair_sheetview_show_zeroes
from markitdown._base_converter import DocumentConverterResult

NO_TEXT_MESSAGE = "未偵測到可抽取文字，可能需要 OCR"
MAX_BYTES = 50 * 1024 * 1024

SUPPORTED = {
    ".pdf": ("pdf", "application/pdf"),
    ".docx": ("docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    ".xlsx": ("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
}
LEGACY_HINT = {
    ".doc": "舊版 Word（.doc）暫不支援，請在 Word「另存新檔」為 .docx 再轉換。",
    ".xls": "舊版 Excel（.xls）暫不支援，請在 Excel「另存新檔」為 .xlsx 再轉換。",
    ".xlsm": "含巨集的 Excel（.xlsm）暫不支援，請另存為 .xlsx 再轉換。",
}

# 傳給 MarkItDown 的 HTML→Markdown 選項：底線不加反斜線（WT_1001 不會變成 WT\_1001）。
# GFM 字中底線本身不會變斜體；「*」照樣跳脫，避免 Markdown 閱讀器把內容變成斜體。
MARKDOWN_OPTIONS = {"escape_underscores": False}

_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_CID_RE = re.compile(r"\(cid:\d+\)")
_KANGXI_RE = re.compile("[⼀-⿕]")


class ConversionError(Exception):
    """轉換失敗或結果不可用。message 會直接顯示給使用者。"""

    def __init__(self, code: str, message: str, http_status: int = 422):
        super().__init__(message)
        self.code = code
        self.message = message
        self.http_status = http_status


@dataclass
class ConversionResult:
    markdown: str
    output_filename: str
    kind: str
    warnings: list[str] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


# ---------------------------------------------------------------------------
# XLSX：沿用 MarkItDown XlsxConverter，只改表格渲染
# ---------------------------------------------------------------------------

def _format_cell(value: Any) -> str:
    """把 openpyxl 讀到的原始值轉成文字；空白就是空白。"""
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value != value:  # NaN：不應出現，出現亦不補字
            return ""
        return repr(value)
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, dt.timedelta):
        return str(value)
    return str(value)


def _trim_leading_blank(rows: list[list[str]]) -> list[list[str]]:
    """只去掉表格外圍（上方、左方、右方）的整行／整欄空白；表格中間的空行空格全部保留。"""
    while rows and not any(rows[0]):
        rows = rows[1:]
    if not rows:
        return rows
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    lead = 0
    while lead < width and not any(r[lead] for r in rows):
        lead += 1
    tail = width
    while tail > lead and not any(r[tail - 1] for r in rows):
        tail -= 1
    return [r[lead:tail] for r in rows]


def _cell_html(text: str, tag: str) -> str:
    # 「|」會打亂 Markdown 表格欄位，先轉成 \|
    return f"<{tag}>{html.escape(text.replace('|', chr(92) + '|'), quote=False)}</{tag}>"


def _rows_to_html(rows: list[list[str]]) -> str:
    head, *body = rows
    parts = ["<table><thead><tr>", *(_cell_html(c, "th") for c in head), "</tr></thead><tbody>"]
    for row in body:
        parts.append("<tr>" + "".join(_cell_html(c, "td") for c in row) + "</tr>")
    parts.append("</tbody></table>")
    return "".join(parts)


def _scan_workbook(data: bytes) -> dict[str, Any]:
    """找出隱藏工作表、圖片，以及「有公式但沒有已計算數值」的儲存格。"""
    info: dict[str, Any] = {"hidden": [], "uncached": {}, "has_images": False}
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        names = zf.namelist()
        info["has_images"] = any(n.startswith("xl/media/") for n in names)
        has_formula = any(
            n.startswith("xl/worksheets/") and n.endswith(".xml")
            and (b"<f>" in (raw := zf.read(n)) or b"<f " in raw)
            for n in names
        )

    wb_f = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False, keep_links=False)
    try:
        info["hidden"] = [ws.title for ws in wb_f.worksheets if ws.sheet_state != "visible"]
        if not has_formula:
            return info
        formulas: dict[str, dict[tuple[int, int], str]] = {}
        for ws in wb_f.worksheets:
            cells = {}
            for row in ws.iter_rows():
                for c in row:
                    if getattr(c, "data_type", None) == "f":
                        cells[(c.row, c.column)] = c.coordinate
            if cells:
                formulas[ws.title] = cells
    finally:
        wb_f.close()
    if not formulas:
        return info

    wb_v = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True, keep_links=False)
    try:
        for title, cells in formulas.items():
            have_value = set()
            for row in wb_v[title].iter_rows():
                for c in row:
                    pos = (getattr(c, "row", None), getattr(c, "column", None))
                    if pos in cells and c.value is not None:
                        have_value.add(pos)
            missing = [coord for pos, coord in cells.items() if pos not in have_value]
            if missing:
                info["uncached"][title] = missing
    finally:
        wb_v.close()
    return info


class FaithfulXlsxConverter(XlsxConverter):
    """MarkItDown XlsxConverter，讀取參數改為保留原始值：

    header=None      第一行照樣做表頭，但不會被 pandas 改名（Unnamed: 1、數量.1）
    dtype=object     整數不會變成 12.0
    na_filter=False  空白保持空白；儲存格內文字 "N/A"、"NULL"、"#N/A" 照原樣保留
    """

    def convert(self, file_stream: BinaryIO, stream_info: StreamInfo, **kwargs: Any) -> DocumentConverterResult:
        report: dict[str, Any] = kwargs.pop("kary_report", {})
        start = file_stream.tell()
        read_args = dict(sheet_name=None, engine="openpyxl", header=None, dtype=object, na_filter=False)
        try:
            sheets = pd.read_excel(file_stream, **read_args)
        except TypeError as exc:  # 與 MarkItDown 相同的 showZeroes 修復
            if "showZeroes" not in str(exc):
                raise
            sheets = pd.read_excel(_repair_sheetview_show_zeroes(file_stream, start), **read_args)

        out: list[str] = []
        empty: list[str] = []
        for name, frame in sheets.items():
            rows = _trim_leading_blank([[_format_cell(v) for v in r] for r in frame.values.tolist()])
            out.append(f"## {name}")
            if rows:
                out.append(self._html_converter.convert_string(_rows_to_html(rows), **kwargs).markdown.strip())
            else:
                empty.append(str(name))
        report["sheets"] = [str(n) for n in sheets]
        report["empty_sheets"] = empty
        return DocumentConverterResult(markdown="\n\n".join(out))


# ---------------------------------------------------------------------------
# MarkItDown 實例：只登記 V1 需要的三個轉換器，不載入插件、不接雲端服務
# ---------------------------------------------------------------------------

_md = MarkItDown(enable_builtins=False, enable_plugins=False)
_md.register_converter(PdfConverter())
_md.register_converter(DocxConverter())
_md.register_converter(FaithfulXlsxConverter())
_lock = threading.Lock()


def _page_list(pages: list[int]) -> str:
    spans: list[str] = []
    start = prev = pages[0]
    for p in pages[1:] + [None]:  # type: ignore[list-item]
        if p is not None and p == prev + 1:
            prev = p
            continue
        spans.append(str(start) if start == prev else f"{start}–{prev}")
        if p is not None:
            start = prev = p
    return "、".join(spans)


def _sniff(data: bytes, ext: str) -> None:
    label = {".pdf": "PDF", ".docx": "Word（.docx）", ".xlsx": "Excel（.xlsx）"}[ext]
    if ext == ".pdf":
        if b"%PDF-" not in data[:1024]:
            raise ConversionError("BAD_FILE", "檔案副檔名是 .pdf，但內容不是 PDF，或檔案已損壞。")
        return
    if data.startswith(_OLE_MAGIC):
        raise ConversionError(
            "ENCRYPTED_OR_LEGACY",
            f"這個{label}檔設有開啟密碼，或其實是舊版格式（.doc / .xls）。請先在 Office 移除密碼，或另存為 {ext} 再轉換。",
        )
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            names = set(zf.namelist())
    except zipfile.BadZipFile:
        raise ConversionError("BAD_FILE", f"檔案內容不是有效的{label}，或檔案已損壞。") from None
    is_docx = "word/document.xml" in names
    is_xlsx = "xl/workbook.xml" in names
    if ext == ".docx" and not is_docx:
        hint = "內容似乎是 Excel 檔，請改用 .xlsx 副檔名。" if is_xlsx else "檔案內容不是有效的 Word（.docx）。"
        raise ConversionError("BAD_FILE", hint)
    if ext == ".xlsx" and not is_xlsx:
        hint = "內容似乎是 Word 檔，請改用 .docx 副檔名。" if is_docx else "檔案內容不是有效的 Excel（.xlsx）。"
        raise ConversionError("BAD_FILE", hint)


def _explain_failure(exc: FileConversionException) -> ConversionError:
    for attempt in exc.attempts or []:
        if not attempt.exc_info:
            continue
        err_type, err, _ = attempt.exc_info
        name = err_type.__name__
        if "Password" in name or "Encrypt" in name:
            return ConversionError("ENCRYPTED", "PDF 設有開啟密碼，請先移除密碼再轉換。")
        return ConversionError("CONVERT_FAILED", f"轉換失敗（{name}: {err}）。檔案可能已損壞，請用 Office / PDF 閱讀器開啟確認。")
    return ConversionError("CONVERT_FAILED", "轉換失敗，檔案可能已損壞。")


def _pdf_diagnostics(data: bytes) -> list[int] | None:
    """逐頁計算可抽取字元數；只作檢查用途，不影響輸出內容。"""
    try:
        counts = []
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            for page in pdf.pages:
                counts.append(sum(1 for c in page.chars if c.get("text", "").strip()))
                page.close()
        return counts
    except Exception:
        return None


def _postprocess_pdf(markdown: str, data: bytes, result: ConversionResult) -> str:
    markdown = markdown.replace("\x0c", "\n")
    cid_hits = len(_CID_RE.findall(markdown))
    usable = re.sub(r"\s+", "", _CID_RE.sub("", markdown))
    counts = _pdf_diagnostics(data)
    if counts is not None:
        result.stats["pages"] = len(counts)
    if not usable:
        raise ConversionError("NO_TEXT", NO_TEXT_MESSAGE)

    if counts:
        blank = [i + 1 for i, n in enumerate(counts) if n == 0]
        if blank:
            result.warnings.append(
                f"第 {_page_list(blank)} 頁（共 {len(counts)} 頁）{NO_TEXT_MESSAGE}；這些頁的內容沒有包括在輸出內。"
            )
    if cid_hits:
        result.warnings.append(
            f"有 {cid_hits} 處字元無法解碼，輸出中顯示為 (cid:數字)。該部分可能需要 OCR，或請對方重新匯出 PDF。"
        )
    kangxi = len(_KANGXI_RE.findall(markdown))
    if kangxi:
        markdown = _KANGXI_RE.sub(lambda m: unicodedata.normalize("NFKC", m.group()), markdown)
        result.warnings.append(
            f"已把 {kangxi} 個「康熙部首」字元還原為標準漢字（例如 ⾦→金），方便搜尋及複製到 Excel 比對。"
        )
    return markdown


def _docx_warnings(data: bytes, result: ConversionResult) -> None:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        names = zf.namelist()
        images = [n for n in names if n.startswith("word/media/")]
        hf_text = any(
            re.match(r"word/(header|footer)\d*\.xml$", n) and re.search(rb"<w:t[ >][^<]*\S", zf.read(n))
            for n in names
        )
    if images:
        result.warnings.append(f"文件包含 {len(images)} 個圖片檔：圖片內的文字不會轉換，輸出中只保留圖片位置。")
    if hf_text:
        result.warnings.append("文件的頁首／頁尾有文字，MarkItDown 不會轉換頁首／頁尾內容。")


def _xlsx_warnings(data: bytes, report: dict[str, Any], result: ConversionResult) -> None:
    sheets = report.get("sheets", [])
    result.stats["sheets"] = len(sheets)
    result.stats["sheet_names"] = sheets
    for name in report.get("empty_sheets", []):
        result.warnings.append(f"工作表「{name}」沒有資料，輸出中只保留工作表名稱。")
    try:
        info = _scan_workbook(data)
    except Exception:
        return
    for name in info["hidden"]:
        result.warnings.append(f"工作表「{name}」在 Excel 內是隱藏的，內容已一併輸出。")
    for name, cells in info["uncached"].items():
        sample = "、".join(cells[:8]) + ("…" if len(cells) > 8 else "")
        result.warnings.append(
            f"工作表「{name}」有 {len(cells)} 個公式儲存格沒有已計算數值（{sample}），輸出中留空。"
            "請在 Excel 開啟檔案、儲存後再轉換。"
        )
    if info["has_images"]:
        result.warnings.append("活頁簿內有圖片或圖表圖片，這些不會轉換。")


def convert_file(data: bytes, filename: str) -> ConversionResult:
    name = PurePath(filename.replace("\\", "/")).name or "document"
    ext = PurePath(name).suffix.lower()
    if ext not in SUPPORTED:
        msg = LEGACY_HINT.get(ext, f"V1 只支援 PDF、DOCX、XLSX，未支援「{ext or '無副檔名'}」。")
        raise ConversionError("UNSUPPORTED", msg, 415)
    if not data:
        raise ConversionError("EMPTY_FILE", "檔案是空的（0 bytes）。", 400)
    if len(data) > MAX_BYTES:
        raise ConversionError("TOO_LARGE", f"檔案超過 {MAX_BYTES // 1024 // 1024} MB 上限。", 413)
    _sniff(data, ext)

    kind, mimetype = SUPPORTED[ext]
    result = ConversionResult(markdown="", output_filename=PurePath(name).stem + ".md", kind=kind)
    report: dict[str, Any] = {}
    extra = {**MARKDOWN_OPTIONS, **({"kary_report": report} if kind == "xlsx" else {})}
    try:
        with _lock:
            converted = _md.convert_stream(
                io.BytesIO(data),
                stream_info=StreamInfo(extension=ext, mimetype=mimetype, filename=name),
                **extra,
            )
    except FileConversionException as exc:
        raise _explain_failure(exc) from exc

    markdown = converted.markdown or ""
    if kind == "pdf":
        markdown = _postprocess_pdf(markdown, data, result)
    elif kind == "docx":
        _docx_warnings(data, result)
    else:
        _xlsx_warnings(data, report, result)

    markdown = markdown.strip()
    if not markdown:
        if kind == "pdf":
            raise ConversionError("NO_TEXT", NO_TEXT_MESSAGE)
        raise ConversionError("EMPTY_RESULT", "檔案內沒有可轉換的文字內容，未產生 Markdown。")
    result.markdown = markdown + "\n"
    result.stats["characters"] = len(result.markdown)
    return result
