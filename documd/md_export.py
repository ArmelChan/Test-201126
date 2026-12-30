"""Markdown → DOCX / XLSX / PDF。

三條路徑都先用 Pandoc（pypandoc_binary 內附的本機執行檔）讀 Markdown，
所以三種輸出對同一份 Markdown 的理解一致：
  MD → DOCX：Pandoc docx writer（加 reference.docx：表格框線、繁中字型）
  MD → XLSX：Pandoc JSON AST → openpyxl，只匯出表格，儲存格一律寫成文字
  MD → PDF ：Pandoc JSON AST → reportlab（A4，內嵌 Noto Sans HK）——見 md_pdf.py

Pandoc 以 --sandbox 執行：不會讀取其他本機檔案，亦不會下載網上圖片。
Pandoc 的暫存目錄每次轉換後即刪除。
"""

from __future__ import annotations

import base64
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path, PurePath
from typing import Any

from errors import ConversionError

ROOT = Path(__file__).resolve().parent
REFERENCE_DOCX = ROOT / "assets" / "reference.docx"
MAX_MD_BYTES = 5 * 1024 * 1024
MD_EXTENSIONS = {".md", ".markdown"}
# gfm：GitHub 風格 Markdown（管線表格、任務清單）；關閉 emoji 簡碼，避免 :smile: 變成字型沒有的符號
PANDOC_FROM = "gfm-emoji"

MIME = {
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "pdf": "application/pdf",
}


@dataclass
class ExportResult:
    content: bytes
    output_filename: str
    kind: str
    mime: str
    warnings: list[str] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "output_filename": self.output_filename,
            "mime": self.mime,
            "file_b64": base64.b64encode(self.content).decode("ascii"),
            "size": len(self.content),
            "warnings": self.warnings,
            "stats": self.stats,
        }


# ---------------------------------------------------------------------------
# 讀入 Markdown
# ---------------------------------------------------------------------------

def decode_markdown(data: bytes) -> str:
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = data.decode("utf-16")
    else:
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            raise ConversionError(
                "BAD_ENCODING",
                "Markdown 檔不是 UTF-8 編碼。請用記事本／VS Code 開啟，另存為「UTF-8」後再轉換。",
            ) from None
    if "\x00" in text:
        raise ConversionError("BAD_FILE", "檔案內容不是文字，未能當作 Markdown 處理。")
    return text.replace("\r\n", "\n").replace("\r", "\n")


# ---------------------------------------------------------------------------
# Pandoc
# ---------------------------------------------------------------------------

def pandoc_path() -> str:
    try:
        import pypandoc

        path = pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        path = ""
    if not path or not Path(path).exists():
        raise ConversionError(
            "MISSING_PANDOC",
            "缺少 Pandoc，未能轉換 Markdown。請刪除 .venv 資料夾後重新執行啟動檔，以重新安裝依賴。",
            500,
        )
    return path


def run_pandoc(args: list[str], text: str) -> tuple[bytes, str]:
    exe = pandoc_path()
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
    with tempfile.TemporaryDirectory(prefix="documd-pandoc-") as tmp:
        env = {**os.environ, "TMPDIR": tmp, "TEMP": tmp, "TMP": tmp}
        try:
            proc = subprocess.run(
                [exe, "--sandbox", "-f", PANDOC_FROM, *args],
                input=text.encode("utf-8"), capture_output=True, timeout=180, env=env, creationflags=flags,
                cwd=tmp,  # 萬一 Pandoc 寫出任何檔案，都只會在這個暫存目錄內，轉換後即刪除
            )
        except subprocess.TimeoutExpired:
            raise ConversionError("TIMEOUT", "Pandoc 處理超過 3 分鐘，已停止。請把 Markdown 分拆後再試。") from None
        except OSError as exc:
            raise ConversionError("MISSING_PANDOC", f"未能執行 Pandoc（{exc}）。請重新安裝依賴。", 500) from None
    if proc.returncode != 0:
        detail = proc.stderr.decode("utf-8", "replace").strip().splitlines()[-1:] or [""]
        raise ConversionError("PANDOC_FAILED", f"Pandoc 轉換失敗：{detail[0]}")
    return proc.stdout, proc.stderr.decode("utf-8", "replace")


def pandoc_ast(text: str) -> dict[str, Any]:
    out, _ = run_pandoc(["-t", "json"], text)
    return json.loads(out)


# ---------------------------------------------------------------------------
# AST → 純文字
# ---------------------------------------------------------------------------

_BR_RE = re.compile(r"^<br\s*/?>$", re.I)


def is_cjk(ch: str) -> bool:
    if not ch:
        return False
    o = ord(ch)
    return (
        0x2E80 <= o <= 0x9FFF or 0xAC00 <= o <= 0xD7AF or 0xF900 <= o <= 0xFAFF
        or 0xFF00 <= o <= 0xFFEF or 0x20000 <= o <= 0x3FFFF
    )


def soft_break(prev: str, nxt: str) -> str:
    """中文行內換行不加空格；英文之間加一個空格。"""
    return "" if is_cjk(prev[-1:]) and is_cjk(nxt[:1]) else " "


def inline_text(inlines: list[dict]) -> str:
    out: list[str] = []
    for i, node in enumerate(inlines):
        t, c = node["t"], node.get("c")
        if t == "Str":
            out.append(c)
        elif t == "Space":
            out.append(" ")
        elif t == "SoftBreak":
            nxt = inline_text(inlines[i + 1:i + 2])
            out.append(soft_break("".join(out), nxt))
        elif t == "LineBreak":
            out.append("\n")
        elif t in ("Code", "Math"):
            out.append(c[1])
        elif t == "RawInline":
            out.append("\n" if _BR_RE.match(c[1].strip()) else c[1])
        elif t in ("Emph", "Strong", "Strikeout", "Superscript", "Subscript", "SmallCaps", "Underline"):
            out.append(inline_text(c))
        elif t == "Quoted":
            q = ("“", "”") if c[0]["t"] == "DoubleQuote" else ("‘", "’")
            out.append(q[0] + inline_text(c[1]) + q[1])
        elif t in ("Link", "Image", "Span", "Cite"):
            out.append(inline_text(c[1]))
        elif t == "Note":
            pass
    return "".join(out)


def blocks_text(blocks: list[dict]) -> str:
    parts = []
    for b in blocks:
        if b["t"] in ("Plain", "Para", "Header"):
            parts.append(inline_text(b["c"] if b["t"] != "Header" else b["c"][2]))
        elif b["t"] == "CodeBlock":
            parts.append(b["c"][1])
        elif b["t"] == "RawBlock":
            parts.append(b["c"][1])
        elif b["t"] in ("BulletList", "OrderedList"):
            items = b["c"] if b["t"] == "BulletList" else b["c"][1]
            parts.extend(blocks_text(item) for item in items)
        elif b["t"] in ("BlockQuote", "Div"):
            parts.append(blocks_text(b["c"] if b["t"] == "BlockQuote" else b["c"][1]))
        elif b["t"] == "LineBlock":
            parts.append("\n".join(inline_text(line) for line in b["c"]))
    return "\n".join(p for p in parts if p)


def table_rows(table: dict) -> tuple[list[list[str]], int, list[str]]:
    """回傳（所有行的純文字、表頭行數、各欄對齊）。"""
    _, _caption, colspecs, head, bodies, foot = table["c"]
    aligns = [spec[0]["t"] for spec in colspecs]

    def cells(row) -> list[str]:
        out: list[str] = []
        for cell in row[1]:
            _attr, _align, _rowspan, colspan, blocks = cell
            out.append(blocks_text(blocks))
            out.extend([""] * (colspan - 1))
        return out

    head_rows = [cells(r) for r in head[1]]
    body_rows: list[list[str]] = []
    for body in bodies:
        body_rows += [cells(r) for r in body[2]] + [cells(r) for r in body[3]]
    foot_rows = [cells(r) for r in foot[1]]
    rows = head_rows + body_rows + foot_rows
    width = max((len(r) for r in rows), default=0)
    rows = [r + [""] * (width - len(r)) for r in rows]
    return rows, len(head_rows), aligns


def iter_tables(blocks: list[dict], state: dict | None = None):
    """按文件次序產生（最近的上方標題, Table 節點）。"""
    state = state if state is not None else {"heading": None}
    for b in blocks:
        t = b["t"]
        if t == "Header":
            state["heading"] = inline_text(b["c"][2]).strip() or None
        elif t == "Table":
            yield state["heading"], b
        elif t in ("BlockQuote",):
            yield from iter_tables(b["c"], state)
        elif t in ("Div", "Figure"):
            yield from iter_tables(b["c"][-1], state)
        elif t in ("BulletList", "OrderedList"):
            for item in (b["c"] if t == "BulletList" else b["c"][1]):
                yield from iter_tables(item, state)


# ---------------------------------------------------------------------------
# MD → DOCX
# ---------------------------------------------------------------------------

def md_to_docx(text: str, stem: str) -> ExportResult:
    args = ["-t", "docx", "-o", "-"]
    if REFERENCE_DOCX.exists():
        args += ["--reference-doc", str(REFERENCE_DOCX)]
    content, stderr = run_pandoc(args, text)
    result = ExportResult(content, stem + ".docx", "docx", MIME["docx"])
    blocked = len(re.findall(r"Could not fetch resource|not allowed in sandbox|fetching", stderr, re.I))
    if blocked:
        result.warnings.append(f"有 {blocked} 個圖片連結沒有嵌入（工具不會下載網上或本機圖片），Word 檔內只保留圖片說明文字。")
    from docx import Document  # python-docx 只用來統計，確認輸出可開啟

    doc = Document(io.BytesIO(content))
    result.stats = {
        "headings": sum(1 for p in doc.paragraphs if p.style.name.startswith("Heading")),
        "tables": len(doc.tables),
        "paragraphs": len(doc.paragraphs),
    }
    return result


# ---------------------------------------------------------------------------
# MD → XLSX
# ---------------------------------------------------------------------------

_SHEET_BAD = re.compile(r"[\[\]:*?/\\]")
EXCEL_CELL_LIMIT = 32767


def safe_sheet_name(raw: str | None, fallback: str, taken: set[str]) -> tuple[str, str | None]:
    """回傳（合法且不重覆的工作表名稱, 修改原因或 None）。"""
    reasons = []
    name = raw if raw else fallback
    cleaned = _SHEET_BAD.sub("_", name)
    if cleaned != name:
        reasons.append("含有 Excel 不接受的字元 [ ] : * ? / \\")
    cleaned = "".join(ch for ch in cleaned if unicodedata.category(ch) != "Cc")
    stripped = cleaned.strip().strip("'").strip()
    if stripped != cleaned:
        reasons.append("首尾不可為單引號或空格")
    cleaned = stripped or fallback
    if cleaned.lower() == "history":
        cleaned += "_1"
        reasons.append("History 是 Excel 保留名稱")
    if len(cleaned) > 31:
        cleaned = cleaned[:31].rstrip()
        reasons.append("超過 31 字元")
    base, n, final = cleaned, 2, cleaned
    while final.lower() in taken:
        suffix = f" ({n})"
        final = base[: 31 - len(suffix)].rstrip() + suffix
        n += 1
    if final != cleaned:
        reasons.append("與其他工作表同名")
    taken.add(final.lower())
    return final, ("、".join(reasons) if reasons else None)


def _display_width(text: str) -> int:
    return max((sum(2 if is_cjk(ch) else 1 for ch in line) for line in text.split("\n")), default=0)


def md_to_xlsx(text: str, stem: str) -> ExportResult:
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    ast = pandoc_ast(text)
    tables = list(iter_tables(ast["blocks"]))
    if not tables:
        raise ConversionError(
            "NO_TABLE",
            "Markdown 內沒有表格，未產生 Excel 檔。MD → XLSX 只匯出 Markdown 表格（| 欄 | 欄 | 格式）。",
        )

    wb = Workbook()
    wb.remove(wb.active)
    taken: set[str] = set()
    warnings: list[str] = []
    sheets: list[dict[str, Any]] = []
    bold, head_fill = Font(bold=True), PatternFill("solid", fgColor="EDEFF3")
    wrap = Alignment(wrap_text=True, vertical="top")
    removed_chars = 0

    for index, (heading, table) in enumerate(tables, start=1):
        fallback = f"Table_{index:02d}"
        name, reason = safe_sheet_name(heading, fallback, taken)
        if reason:
            warnings.append(f"第 {index} 個表格：工作表名稱「{heading or fallback}」改為「{name}」（{reason}）。")
        ws = wb.create_sheet(name)
        rows, head_count, _aligns = table_rows(table)
        widths: list[int] = [0] * (len(rows[0]) if rows else 0)
        for r, row in enumerate(rows, start=1):
            for c, value in enumerate(row, start=1):
                clean = ILLEGAL_CHARACTERS_RE.sub("", value)
                removed_chars += len(value) - len(clean)
                if len(clean) > EXCEL_CELL_LIMIT:
                    raise ConversionError(
                        "CELL_TOO_LONG",
                        f"工作表「{name}」{get_column_letter(c)}{r} 超過 Excel 每格 32,767 字元上限，未產生檔案。",
                    )
                cell = ws.cell(row=r, column=c)
                cell.value = clean
                cell.data_type = "s"        # 一律文字：00123 不變 123，=1+1 不會當作公式
                cell.number_format = "@"
                if "\n" in clean:
                    cell.alignment = wrap
                if r <= head_count:
                    cell.font, cell.fill = bold, head_fill
                widths[c - 1] = max(widths[c - 1], _display_width(clean))
        for c, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c)].width = min(max(w + 2, 8), 60)
        if head_count:
            ws.freeze_panes = ws.cell(row=head_count + 1, column=1)
        sheets.append({"name": name, "rows": len(rows), "columns": len(widths)})

    if removed_chars:
        warnings.append(f"已移除 {removed_chars} 個 Excel 不接受的控制字元。")
    buf = io.BytesIO()
    wb.save(buf)
    result = ExportResult(buf.getvalue(), stem + ".xlsx", "xlsx", MIME["xlsx"], warnings)
    result.stats = {"sheets": len(sheets), "sheet_names": [s["name"] for s in sheets], "tables": sheets}
    return result


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------

def export_markdown(data: bytes, filename: str, target: str) -> ExportResult:
    name = PurePath(filename.replace("\\", "/")).name or "document.md"
    ext = PurePath(name).suffix.lower()
    if ext not in MD_EXTENSIONS:
        raise ConversionError("BAD_TARGET", f"只有 Markdown（.md）可以轉成 {target.upper()}。", 400)
    if target not in MIME:
        raise ConversionError("BAD_TARGET", f"不支援輸出格式「{target}」。", 400)
    if not data:
        raise ConversionError("EMPTY_FILE", "檔案是空的（0 bytes）。", 400)
    if len(data) > MAX_MD_BYTES:
        raise ConversionError("TOO_LARGE", f"Markdown 檔超過 {MAX_MD_BYTES // 1024 // 1024} MB 上限。", 413)
    text = decode_markdown(data)
    if not text.strip():
        raise ConversionError("EMPTY_FILE", "Markdown 檔沒有內容，未產生檔案。", 400)

    stem = PurePath(name).stem
    if target == "docx":
        return md_to_docx(text, stem)
    if target == "xlsx":
        return md_to_xlsx(text, stem)
    import md_pdf

    return md_pdf.md_to_pdf(text, stem)
