"""DocuMD 轉檔：精簡引擎（lite）。

只用常見 Python 套件（pdfplumber、python-docx、openpyxl、reportlab），
供 Claude.ai 對話沙盒等「沒有 MarkItDown／Pandoc」的環境使用。
規則與 documd（repo 引擎）一致；輸出細節可能略有不同，見 reference.md。
"""

from __future__ import annotations

import datetime as dt
import io
import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

NO_TEXT_MESSAGE = "未偵測到可抽取文字，可能需要 OCR"
SKILL_DIR = Path(__file__).resolve().parents[1]
FONT_PATH = SKILL_DIR / "assets" / "fonts" / "NotoSansHK-Regular.ttf"
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class ConversionError(Exception):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code, self.message = code, message


@dataclass
class Result:
    data: bytes
    filename: str
    warnings: list[str] = field(default_factory=list)
    stats: dict = field(default_factory=dict)


def _need(module: str, pip_name: str):
    try:
        return __import__(module)
    except ImportError:
        raise ConversionError("MISSING_DEPENDENCY", f"缺少 Python 套件「{pip_name}」：請執行 pip install {pip_name}") from None


def _page_list(pages: list[int]) -> str:
    spans, start, prev = [], pages[0], pages[0]
    for p in pages[1:] + [None]:
        if p is not None and p == prev + 1:
            prev = p
            continue
        spans.append(str(start) if start == prev else f"{start}–{prev}")
        if p is not None:
            start = prev = p
    return "、".join(spans)


def _sniff_zip(data: bytes, ext: str) -> None:
    label = {".docx": "Word（.docx）", ".xlsx": "Excel（.xlsx）"}[ext]
    if data.startswith(_OLE_MAGIC):
        raise ConversionError("ENCRYPTED_OR_LEGACY", f"這個{label}檔設有開啟密碼，或其實是舊版格式（.doc / .xls）。請移除密碼或另存為 {ext} 再轉換。")
    try:
        names = set(zipfile.ZipFile(io.BytesIO(data)).namelist())
    except zipfile.BadZipFile:
        raise ConversionError("BAD_FILE", f"檔案內容不是有效的{label}，或檔案已損壞。") from None
    key = "word/document.xml" if ext == ".docx" else "xl/workbook.xml"
    if key not in names:
        raise ConversionError("BAD_FILE", f"檔案內容不是有效的{label}。")


def _md_cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\r", "").replace("\n", " ").strip()


def _md_table(rows: list[list[str]]) -> str:
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    lines = ["| " + " | ".join(_md_cell(c) for c in rows[0]) + " |", "| " + " | ".join(["---"] * width) + " |"]
    lines += ["| " + " | ".join(_md_cell(c) for c in r) + " |" for r in rows[1:]]
    return "\n".join(lines)


# =========================================================================
# 1. PDF → MD
# =========================================================================

def pdf_to_md(data: bytes, stem: str) -> Result:
    pdfplumber = _need("pdfplumber", "pdfplumber")
    if b"%PDF-" not in data[:1024]:
        raise ConversionError("BAD_FILE", "檔案副檔名是 .pdf，但內容不是 PDF，或檔案已損壞。")
    pages: list[str] = []
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            for page in pdf.pages:
                pages.append((page.extract_text() or "").replace("\x0c", "\n").strip())
    except Exception as exc:
        name = type(exc).__name__
        if "Password" in name or "Encrypt" in name or "password" in str(exc).lower():
            raise ConversionError("ENCRYPTED", "PDF 設有開啟密碼，請先移除密碼再轉換。") from None
        raise ConversionError("CONVERT_FAILED", f"轉換失敗（{name}）。檔案可能已損壞。") from None
    usable = [i for i, t in enumerate(pages) if re.sub(r"\s+|\(cid:\d+\)", "", t)]
    if not usable:
        raise ConversionError("NO_TEXT", NO_TEXT_MESSAGE)
    res = Result(b"", stem + ".md", stats={"pages": len(pages)})
    blank = [i + 1 for i in range(len(pages)) if i not in usable]
    if blank:
        res.warnings.append(f"第 {_page_list(blank)} 頁（共 {len(pages)} 頁）{NO_TEXT_MESSAGE}；這些頁的內容沒有包括在輸出內。")
    text = "\n\n".join(pages[i] for i in usable)
    cid = len(re.findall(r"\(cid:\d+\)", text))
    if cid:
        res.warnings.append(f"有 {cid} 處字元無法解碼，輸出中顯示為 (cid:數字)。該部分可能需要 OCR。")
    kangxi = re.findall("[⼀-⿕]", text)
    if kangxi:
        text = re.sub("[⼀-⿕]", lambda m: unicodedata.normalize("NFKC", m.group()), text)
        res.warnings.append(f"已把 {len(kangxi)} 個「康熙部首」字元還原為標準漢字（例如 ⾦→金）。")
    res.data = (text.strip() + "\n").encode("utf-8")
    return res


# =========================================================================
# 2. DOCX → MD
# =========================================================================

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _num_formats(doc) -> dict[tuple[str, str], str]:
    """(numId, ilvl) → numFmt（bullet / decimal …）。"""
    out: dict[tuple[str, str], str] = {}
    try:
        root = doc.part.numbering_part.element
    except Exception:
        return out
    abstract = {}
    for an in root.findall(f"{_W}abstractNum"):
        lv = {}
        for lvl in an.findall(f"{_W}lvl"):
            fmt = lvl.find(f"{_W}numFmt")
            lv[lvl.get(f"{_W}ilvl")] = fmt.get(f"{_W}val") if fmt is not None else "decimal"
        abstract[an.get(f"{_W}abstractNumId")] = lv
    for num in root.findall(f"{_W}num"):
        ref = num.find(f"{_W}abstractNumId")
        for ilvl, fmt in abstract.get(ref.get(f"{_W}val") if ref is not None else "", {}).items():
            out[(num.get(f"{_W}numId"), ilvl)] = fmt
    return out


def _runs_md(paragraph) -> str:
    from docx.text.run import Run

    parts: list[str] = []
    runs = []
    for child in paragraph._p.iterchildren():          # 一般 run 及超連結內的 run（paragraph.runs 不含後者）
        if child.tag == f"{_W}r":
            runs.append(Run(child, paragraph))
        elif child.tag == f"{_W}hyperlink":
            runs += [Run(r, paragraph) for r in child.iterchildren(f"{_W}r")]
    for run in runs:
        t = run.text
        if not t:
            continue
        t = t.replace("*", "\\*")
        if run.bold and t.strip():
            t = f"**{t}**"
        elif run.italic and t.strip():
            t = f"*{t}*"
        parts.append(t)
    return re.sub(r"\*\*\*\*", "", "".join(parts)).strip()


def docx_to_md(data: bytes, stem: str) -> Result:
    _need("docx", "python-docx")
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    _sniff_zip(data, ".docx")
    doc = Document(io.BytesIO(data))
    fmts = _num_formats(doc)
    out: list[str] = []
    headings = tables = 0
    prev_list = False
    for el in doc.element.body.iterchildren():
        if el.tag == f"{_W}p":
            p = Paragraph(el, doc)
            text = _runs_md(p)
            if not text:
                continue
            style = (p.style.name if p.style is not None else "") or ""
            m = re.match(r"(?:Heading|標題)\s*(\d)", style)
            if m or style == "Title":
                level = int(m.group(1)) if m else 1
                out.append("#" * min(level, 6) + " " + p.text.strip())
                headings += 1
                prev_list = False
                continue
            numpr = el.find(f"{_W}pPr/{_W}numPr")
            if numpr is not None or style.startswith("List"):
                ilvl = numpr.find(f"{_W}ilvl").get(f"{_W}val") if numpr is not None and numpr.find(f"{_W}ilvl") is not None else "0"
                num_id = numpr.find(f"{_W}numId").get(f"{_W}val") if numpr is not None and numpr.find(f"{_W}numId") is not None else ""
                fmt = fmts.get((num_id, ilvl), "decimal" if "Number" in style else "bullet")
                marker = "-" if fmt in ("bullet", "none") else "1."
                item = "   " * int(ilvl) + f"{marker} {text}"
                if prev_list:
                    out[-1] += "\n" + item
                else:
                    out.append(item)
                prev_list = True
                continue
            out.append(text)
            prev_list = False
        elif el.tag == f"{_W}tbl":
            seen: set = set()                    # 合併儲存格只輸出一次（保留 lxml 元素參照，避免 id 重用）
            rows = []
            for row in Table(el, doc).rows:
                cells = []
                for cell in row.cells:
                    key = cell._tc
                    cells.append("" if key in seen else " ".join(x.text.strip() for x in cell.paragraphs if x.text.strip()))
                    seen.add(key)
                rows.append(cells)
            if rows:
                out.append(_md_table(rows))
                tables += 1
            prev_list = False
    md = "\n\n".join(out).strip()
    if not md:
        raise ConversionError("EMPTY_RESULT", "檔案內沒有可轉換的文字內容，未產生 Markdown。")
    res = Result((md + "\n").encode("utf-8"), stem + ".md", stats={"headings": headings, "tables": tables})
    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    images = [n for n in names if n.startswith("word/media/")]
    if images:
        res.warnings.append(f"文件包含 {len(images)} 個圖片檔：圖片內的文字不會轉換。")
    return res


# =========================================================================
# 3. XLSX → MD
# =========================================================================

def _format_cell(value) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return "" if value != value else repr(value)
    if isinstance(value, dt.datetime):
        return value.date().isoformat() if value.time() == dt.time(0, 0) else value.isoformat(sep=" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    return str(value)


def _trim(rows: list[list[str]]) -> list[list[str]]:
    while rows and not any(rows[0]):
        rows = rows[1:]
    while rows and not any(rows[-1]):
        rows = rows[:-1]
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


def xlsx_to_md(data: bytes, stem: str) -> Result:
    openpyxl = _need("openpyxl", "openpyxl")
    _sniff_zip(data, ".xlsx")
    wb_v = openpyxl.load_workbook(io.BytesIO(data), data_only=True)   # Excel 存檔時的計算結果，不重算
    wb_f = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
    res = Result(b"", stem + ".md")
    out: list[str] = []
    for ws in wb_v.worksheets:                                         # 按原有次序
        out.append(f"## {ws.title}")
        rows = _trim([[_format_cell(c.value) for c in row] for row in ws.iter_rows()])
        if rows:
            out.append(_md_table(rows))
        else:
            res.warnings.append(f"工作表「{ws.title}」沒有資料，輸出中只保留工作表名稱。")
        missing = [c.coordinate for row in wb_f[ws.title].iter_rows() for c in row
                   if c.data_type == "f" and ws[c.coordinate].value is None]
        if missing:
            sample = "、".join(missing[:8]) + ("…" if len(missing) > 8 else "")
            res.warnings.append(f"工作表「{ws.title}」有 {len(missing)} 個公式儲存格沒有已計算數值（{sample}），輸出中留空。請在 Excel 開啟並儲存後再轉換。")
        if ws.sheet_state != "visible":
            res.warnings.append(f"工作表「{ws.title}」是隱藏工作表，已一併輸出。")
    res.stats = {"sheets": len(wb_v.worksheets), "sheet_names": wb_v.sheetnames}
    res.data = ("\n\n".join(out).strip() + "\n").encode("utf-8")
    return res


# =========================================================================
# Markdown 解析（MD → PDF / DOCX / XLSX 共用）
# =========================================================================

_SEP = re.compile(r"^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$")
_LIST = re.compile(r"^(\s*)([-*+]|\d{1,9}[.)])\s+(.*)$")
_HEAD = re.compile(r"^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$")
_FENCE = re.compile(r"^\s{0,3}(```|~~~)")
_HR = re.compile(r"^\s{0,3}([-*_])(\s*\1){2,}\s*$")


def _split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells, buf, i = [], "", 0
    while i < len(s):
        if s[i] == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            buf += "|"
            i += 2
            continue
        if s[i] == "|":
            cells.append(buf.strip())
            buf = ""
        else:
            buf += s[i]
        i += 1
    cells.append(buf.strip())
    return cells


def _is_cjk(ch: str) -> bool:
    return ch and unicodedata.east_asian_width(ch) in ("W", "F")


def _join(lines: list[str]) -> str:
    out = ""
    for ln in (x.strip() for x in lines):
        if not out:
            out = ln
        elif _is_cjk(out[-1]) and _is_cjk(ln[:1]):
            out += ln
        else:
            out += " " + ln
    return out


def parse_md(text: str) -> list[dict]:
    """區塊：heading / para / list / table / code / quote / hr。"""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: list[dict] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            i += 1
            continue
        if _FENCE.match(line):
            fence = _FENCE.match(line).group(1)
            body = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith(fence):
                body.append(lines[i])
                i += 1
            blocks.append({"type": "code", "text": "\n".join(body)})
            i += 1
            continue
        m = _HEAD.match(line)
        if m:
            blocks.append({"type": "heading", "level": len(m.group(1)), "text": m.group(2)})
            i += 1
            continue
        if "|" in line and i + 1 < len(lines) and _SEP.match(lines[i + 1]) and "-" in lines[i + 1]:
            header = _split_row(line)
            rows = [header]
            i += 2
            while i < len(lines) and lines[i].strip() and "|" in lines[i]:
                r = _split_row(lines[i])
                rows.append((r + [""] * len(header))[: len(header)])
                i += 1
            blocks.append({"type": "table", "rows": rows})
            continue
        if _HR.match(line):
            blocks.append({"type": "hr"})
            i += 1
            continue
        if line.lstrip().startswith(">"):
            body = []
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                body.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            blocks.append({"type": "quote", "text": _join([b for b in body if b.strip()])})
            continue
        if _LIST.match(line):
            items = []
            while i < len(lines):
                m = _LIST.match(lines[i])
                if m:
                    items.append({"level": len(m.group(1).expandtabs(4)) // 2, "ordered": m.group(2)[0].isdigit(), "text": m.group(3)})
                    i += 1
                elif lines[i].strip() and lines[i].startswith((" ", "\t")) and items:
                    items[-1]["text"] = _join([items[-1]["text"], lines[i]])
                    i += 1
                else:
                    break
            blocks.append({"type": "list", "items": items})
            continue
        body = []
        while i < len(lines) and lines[i].strip() and not (_HEAD.match(lines[i]) or _FENCE.match(lines[i]) or _LIST.match(lines[i])
                                                            or lines[i].lstrip().startswith(">")
                                                            or ("|" in lines[i] and i + 1 < len(lines) and _SEP.match(lines[i + 1]))):
            body.append(lines[i])
            i += 1
        if body:
            blocks.append({"type": "para", "text": _join(body)})
        else:
            blocks.append({"type": "para", "text": line.strip()})
            i += 1
    return blocks


_INLINE = re.compile(r"(\\[\\`*_{}\[\]()#+\-.!|~])|(`+)(.+?)\2|!\[([^\]]*)\]\([^)]*\)|\[([^\]]+)\]\(([^)]*)\)|\*\*(.+?)\*\*|__(.+?)__|~~(.+?)~~|\*(?!\s)(.+?)(?<!\s)\*")


def inline_runs(text: str, bold=False, italic=False) -> list[tuple[str, bool, bool, bool]]:
    """→ [(文字, 粗體, 斜體, 程式碼)]；連結只保留文字，圖片變成「[圖片：說明]」。"""
    runs: list[tuple[str, bool, bool, bool]] = []
    pos = 0
    for m in _INLINE.finditer(text):
        if m.start() > pos:
            runs.append((text[pos:m.start()], bold, italic, False))
        esc, _, code, img, ltext, _url, b1, b2, strike, it = m.groups()
        if esc:
            runs.append((esc[1], bold, italic, False))
        elif code is not None:
            runs.append((code.strip(), bold, italic, True))
        elif m.group(0).startswith("!["):
            runs.append((f"[圖片：{img or '未命名'}]", bold, italic, False))
        elif ltext is not None:
            runs += inline_runs(ltext, bold, italic)
        elif b1 or b2:
            runs += inline_runs(b1 or b2, True, italic)
        elif strike:
            runs += inline_runs(strike, bold, italic)
        elif it:
            runs += inline_runs(it, bold, True)
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], bold, italic, False))
    return [r for r in runs if r[0]]


def plain(text: str) -> str:
    return re.sub(r"<br\s*/?>", "\n", "".join(r[0] for r in inline_runs(text)), flags=re.I)


def _decode_md(data: bytes) -> str:
    for enc in ("utf-8-sig", "utf-16"):
        try:
            text = data.decode(enc)
            if enc == "utf-16" and not data.startswith((b"\xff\xfe", b"\xfe\xff")):
                continue
            return text
        except UnicodeDecodeError:
            continue
    for enc in ("big5hkscs", "gb18030"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ConversionError("BAD_ENCODING", "Markdown 檔不是 UTF-8（亦不是 Big5／GB18030），請另存為 UTF-8 再轉換。")


# =========================================================================
# 6. MD → XLSX（只匯出表格；一表一工作表；儲存格一律文字）
# =========================================================================

_SHEET_BAD = re.compile(r"[\[\]:*?/\\]")


def safe_sheet_name(raw: str | None, fallback: str, taken: set[str]) -> tuple[str, str | None]:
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


def md_to_xlsx(text: str, stem: str) -> Result:
    _need("openpyxl", "openpyxl")
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    tables, heading = [], None
    for b in parse_md(text):
        if b["type"] == "heading":
            heading = plain(b["text"]).strip()
        elif b["type"] == "table":
            tables.append((heading, b["rows"]))
    if not tables:
        raise ConversionError("NO_TABLE", "Markdown 內沒有表格，未產生 Excel 檔。MD → XLSX 只匯出 Markdown 表格（| 欄 | 欄 | 格式）。")
    wb = Workbook()
    wb.remove(wb.active)
    taken: set[str] = set()
    res = Result(b"", stem + ".xlsx")
    names = []
    for idx, (head, rows) in enumerate(tables, start=1):
        fallback = f"Table_{idx:02d}"
        name, reason = safe_sheet_name(head, fallback, taken)
        if reason:
            res.warnings.append(f"第 {idx} 個表格：工作表名稱「{head or fallback}」改為「{name}」（{reason}）。")
        ws = wb.create_sheet(name)
        names.append(name)
        widths = [0] * len(rows[0])
        for r, row in enumerate(rows, start=1):
            for c, raw in enumerate(row, start=1):
                value = ILLEGAL_CHARACTERS_RE.sub("", plain(raw))
                if len(value) > 32767:
                    raise ConversionError("CELL_TOO_LONG", f"工作表「{name}」{get_column_letter(c)}{r} 超過 Excel 每格 32,767 字元上限，未產生檔案。")
                cell = ws.cell(row=r, column=c)
                cell.value = value
                cell.data_type = "s"        # 一律文字：00123 不變 123，=1+1 不會當作公式
                cell.number_format = "@"
                if "\n" in value:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                if r == 1:
                    cell.font, cell.fill = Font(bold=True), PatternFill("solid", fgColor="EDEFF3")
                widths[c - 1] = max(widths[c - 1], max((sum(2 if _is_cjk(ch) else 1 for ch in ln) for ln in value.split("\n")), default=0))
        for c, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c)].width = min(max(w + 2, 8), 60)
        ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    res.data, res.stats = buf.getvalue(), {"sheets": len(names), "sheet_names": names}
    return res


# =========================================================================
# 5. MD → DOCX
# =========================================================================

def md_to_docx(text: str, stem: str) -> Result:
    _need("docx", "python-docx")
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft JhengHei"
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Microsoft JhengHei")

    def add_runs(par, src: str):
        for t, b, it, code in inline_runs(src):
            parts = re.split(r"<br\s*/?>", t, flags=re.I)
            for k, piece in enumerate(parts):
                run = par.add_run(piece)
                run.bold, run.italic = b or None, it or None
                if code:
                    run.font.name = "Consolas"
                if k < len(parts) - 1:
                    run.add_break()

    headings = tables = 0
    for b in parse_md(text):
        kind = b["type"]
        if kind == "heading":
            add_runs(doc.add_heading("", level=min(b["level"], 9)), b["text"])
            headings += 1
        elif kind == "para":
            add_runs(doc.add_paragraph(), b["text"])
        elif kind == "quote":
            add_runs(doc.add_paragraph(style="Quote"), b["text"])
        elif kind == "code":
            p = doc.add_paragraph()
            code_lines = b["text"].split("\n")
            for k, ln in enumerate(code_lines):
                r = p.add_run(ln)
                r.font.name, r.font.size = "Consolas", Pt(9.5)
                if k < len(code_lines) - 1:
                    r.add_break()
        elif kind == "list":
            for it in b["items"]:
                lvl = min(it["level"], 2)
                style = ("List Number" if it["ordered"] else "List Bullet") + ("" if lvl == 0 else f" {lvl + 1}")
                add_runs(doc.add_paragraph(style=style), it["text"])
        elif kind == "table":
            rows = b["rows"]
            t = doc.add_table(rows=len(rows), cols=len(rows[0]))
            t.style = "Table Grid"
            for r, row in enumerate(rows):
                for c, val in enumerate(row):
                    cell = t.cell(r, c)
                    cell.text = ""
                    add_runs(cell.paragraphs[0], val)
                    if r == 0:
                        for run in cell.paragraphs[0].runs:
                            run.bold = True
            tables += 1
        elif kind == "hr":
            doc.add_paragraph("―" * 20)
    buf = io.BytesIO()
    doc.save(buf)
    return Result(buf.getvalue(), stem + ".docx", stats={"headings": headings, "tables": tables})


# =========================================================================
# 4. MD → PDF（A4 閱讀版，內嵌 Noto Sans HK）
# =========================================================================

def md_to_pdf(text: str, stem: str) -> Result:
    _need("reportlab", "reportlab")
    from xml.sax.saxutils import escape

    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    if not FONT_PATH.exists():
        raise ConversionError("MISSING_FONT", f"找不到繁中字型 {FONT_PATH.name}（應在 assets/fonts/）。")
    if "DocuMDHK" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("DocuMDHK", str(FONT_PATH)))
        pdfmetrics.registerFontFamily("DocuMDHK", normal="DocuMDHK", bold="DocuMDHK", italic="DocuMDHK", boldItalic="DocuMDHK")
    face = pdfmetrics.getFont("DocuMDHK").face
    cmap = face.charToGlyph

    missing: set[str] = set()

    def markup(src: str) -> str:
        out = []
        for t, b, it, code in inline_runs(src):
            for ch in t:
                if not ch.isspace() and ord(ch) not in cmap:
                    missing.add(ch)
            s = escape(t)
            s = re.sub(r"&lt;br\s*/?&gt;", "<br/>", s, flags=re.I)
            if code:
                s = f'<font backColor="#EEF0F3">{s}</font>'
            if b:
                s = f'<font color="#000000"><b>{s}</b></font>'
            out.append(s)
        return "".join(out)

    base = ParagraphStyle("base", fontName="DocuMDHK", fontSize=10.5, leading=16, wordWrap="CJK", spaceAfter=5)
    hs = {lvl: ParagraphStyle(f"h{lvl}", parent=base, fontSize=size, leading=size * 1.35, spaceBefore=8, spaceAfter=6, textColor=colors.HexColor("#1d2330"))
          for lvl, size in {1: 18, 2: 15, 3: 13, 4: 12, 5: 11, 6: 11}.items()}
    cell = ParagraphStyle("cell", parent=base, fontSize=9, leading=12.5, spaceAfter=0)
    code = ParagraphStyle("code", parent=base, fontSize=8.8, leading=12, backColor=colors.HexColor("#F4F5F7"), borderPadding=4, spaceBefore=4, spaceAfter=8)
    quote = ParagraphStyle("quote", parent=base, leftIndent=10, textColor=colors.HexColor("#5d6778"))

    width = A4[0] - 36 * mm
    story: list = []
    tables = 0
    for b in parse_md(text):
        kind = b["type"]
        if kind == "heading":
            story.append(Paragraph(markup(b["text"]), hs[b["level"]]))
        elif kind == "para":
            story.append(Paragraph(markup(b["text"]), base))
        elif kind == "quote":
            story.append(Paragraph(markup(b["text"]), quote))
        elif kind == "code":
            for ch in b["text"]:
                if not ch.isspace() and ord(ch) not in cmap:
                    missing.add(ch)
            story.append(Paragraph(escape(b["text"]).replace(" ", "&nbsp;").replace("\n", "<br/>"), code))
        elif kind == "hr":
            story.append(HRFlowable(width="100%", color=colors.HexColor("#d9dde5")))
        elif kind == "list":
            n: dict[int, int] = {}
            kind_at: dict[int, bool] = {}
            for it in b["items"]:
                lvl = it["level"]
                if kind_at.get(lvl) != it["ordered"]:   # 項目↔編號清單切換時重新編號
                    n[lvl] = 0
                    kind_at[lvl] = it["ordered"]
                n[lvl] = n.get(lvl, 0) + 1
                for deeper in [k for k in n if k > lvl]:
                    del n[deeper]
                    kind_at.pop(deeper, None)
                bullet = f"{n[lvl]}." if it["ordered"] else "•"
                st = ParagraphStyle("li", parent=base, leftIndent=14 + 14 * lvl, bulletIndent=2 + 14 * lvl, spaceAfter=2)
                story.append(Paragraph(markup(it["text"]), st, bulletText=bullet))
            story.append(Spacer(1, 4))
        elif kind == "table":
            rows = b["rows"]
            cols = len(rows[0])
            natural = [max(pdfmetrics.stringWidth(plain(r[c]) or " ", "DocuMDHK", 9) for r in rows) + 10 for c in range(cols)]
            def token_w(v: str) -> float:          # 最長的英數字詞（日期、SKU）盡量不拆開
                toks = re.findall(r"[\x21-\x7e]+", plain(v)) or [""]
                return max(pdfmetrics.stringWidth(t, "DocuMDHK", 9) for t in toks)
            floor = [min(nat, max(30, min(80, max(token_w(r[c]) for r in rows) + 10))) for c, nat in enumerate(natural)]
            if sum(floor) > width:
                floor = [f * width / sum(floor) for f in floor]
            # 一般內容寬度（第 80 百分位），避免單一長備註佔去全部寬度
            target = []
            for c in range(cols):
                ws_ = sorted(pdfmetrics.stringWidth(plain(r[c]) or " ", "DocuMDHK", 9) + 10 for r in rows)
                target.append(max(floor[c], min(natural[c], ws_[int(len(ws_) * 0.8) - 1 if len(ws_) > 1 else 0])))

            def spread(base: list[float], cap: list[float]) -> list[float]:
                extra, grow = width - sum(base), [max(0.0, x - b) for x, b in zip(cap, base)]
                return [b + (g / sum(grow) * extra if sum(grow) else extra / cols) for b, g in zip(base, grow)]

            if sum(natural) <= width:
                widths = natural
            elif sum(target) <= width:              # 先滿足一般內容，餘下寬度給長內容
                widths = spread(target, natural)
            else:                                   # 按比例縮窄，保證不超出版面（長內容自動換行）
                widths = spread(floor, target)
            data = [[Paragraph(markup(v), cell) for v in r] for r in rows]
            t = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT", splitInRow=1)   # 超長儲存格可跨頁
            t.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#b8bfcc")),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EDEFF3")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]))
            story += [t, Spacer(1, 8)]
            tables += 1

    def footer(canvas, doc):
        canvas.setFont("DocuMDHK", 8)
        canvas.setFillColor(colors.HexColor("#8a93a3"))
        canvas.drawCentredString(A4[0] / 2, 10 * mm, f"{doc.page}")

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=18 * mm, bottomMargin=18 * mm,
                            title=stem, author="DocuMD 文件雙向轉檔")
    doc.build(story or [Paragraph(" ", base)], onFirstPage=footer, onLaterPages=footer)
    res = Result(buf.getvalue(), stem + ".pdf", stats={"tables": tables, "pages": doc.page})
    if missing:
        sample = "".join(sorted(missing)[:20])
        res.warnings.append(f"有 {len(missing)} 種字元字型沒有（例如 emoji），PDF 中可能顯示為空白或方格：{sample}")
    if re.search(r"!\[[^\]]*\]\(", text):
        res.warnings.append("圖片不會載入 PDF，只顯示「[圖片：說明]」。")
    return res


# =========================================================================
# 入口
# =========================================================================

ROUTES = {".pdf": ["md"], ".docx": ["md"], ".xlsx": ["md"], ".md": ["pdf", "docx", "xlsx"], ".markdown": ["pdf", "docx", "xlsx"]}


def convert(data: bytes, filename: str, target: str) -> Result:
    name = Path(filename.replace("\\", "/")).name
    ext, stem = Path(name).suffix.lower(), Path(name).stem
    if not data:
        raise ConversionError("EMPTY_FILE", "檔案是空的（0 bytes）。")
    if ext == ".pdf":
        return pdf_to_md(data, stem)
    if ext == ".docx":
        return docx_to_md(data, stem)
    if ext == ".xlsx":
        return xlsx_to_md(data, stem)
    text = _decode_md(data)
    if not text.strip():
        raise ConversionError("EMPTY_FILE", "Markdown 檔沒有內容，未產生檔案。")
    return {"pdf": md_to_pdf, "docx": md_to_docx, "xlsx": md_to_xlsx}[target](text, stem)
