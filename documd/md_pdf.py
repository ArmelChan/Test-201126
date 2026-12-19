"""Markdown → PDF（A4 閱讀版）。

Pandoc JSON AST → reportlab。字型用專案內 fonts/ 的 Noto Sans HK（SIL OFL），
嵌入 PDF，所以任何電腦開啟都一樣，不靠系統字型、不連網。

- 中文斷行（wordWrap=CJK），長英文字／網址會自動斷開，不會超出頁面。
- 表格：欄寬按內容分配、總寬不超過版心；跨頁時重覆表頭；單格太長亦可跨頁。
- 圖片不載入（只顯示說明文字），連結只保留為可點擊文字，不讀取任何外部資源。
- 轉換後檢查每個字元是否在字型內；不在的會在提示中列出（PDF 會顯示為方格）。
"""

from __future__ import annotations

import io
import re
import threading
import unicodedata
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from errors import ConversionError
from md_export import (
    MIME, ROOT, ExportResult, blocks_text, inline_text, pandoc_ast, soft_break,
)

FONT_DIR = ROOT / "fonts"
FONT_FILES = {"DocuMDHK": FONT_DIR / "NotoSansHK-Regular.ttf", "DocuMDHK-Bold": FONT_DIR / "NotoSansHK-Bold.ttf"}
FONT, FONT_BOLD = "DocuMDHK", "DocuMDHK-Bold"
TASK_MARKS = {"☐": "□", "☒": "■"}  # 字型沒有 ☐ ☒，改用外觀相近的 □ ■
_INVISIBLE = {"Cf", "Cc"}
_font_lock = threading.Lock()
_cmap: dict[int, int] | None = None


def font_status() -> tuple[bool, str]:
    missing = [p.name for p in FONT_FILES.values() if not p.exists()]
    if missing:
        return False, f"缺少 PDF 繁中字型檔：fonts/{'、fonts/'.join(missing)}。請重新取得完整工具資料夾。"
    return True, "Noto Sans HK"


def _ensure_fonts() -> dict[int, int]:
    global _cmap
    with _font_lock:
        if _cmap is not None:
            return _cmap
        ok, message = font_status()
        if not ok:
            raise ConversionError("MISSING_FONT", message + "未產生 PDF。", 500)
        from reportlab.lib.fonts import addMapping
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        try:
            for name, path in FONT_FILES.items():
                pdfmetrics.registerFont(TTFont(name, str(path)))
        except Exception as exc:
            raise ConversionError("MISSING_FONT", f"PDF 字型檔無法讀取（{exc}），未產生 PDF。", 500) from None
        # 中文沒有斜體：斜體沿用正體
        addMapping(FONT, 0, 0, FONT)
        addMapping(FONT, 1, 0, FONT_BOLD)
        addMapping(FONT, 0, 1, FONT)
        addMapping(FONT, 1, 1, FONT_BOLD)
        _cmap = pdfmetrics.getFont(FONT).face.charToGlyph
        return _cmap


class _Renderer:
    def __init__(self, width: float):
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_LEFT
        from reportlab.lib.styles import ParagraphStyle

        self.colors = colors
        self.width = width
        self.chars: set[str] = set()
        self.images = 0
        self.raw = 0
        self.tables = 0
        self.headings = 0
        base = ParagraphStyle("body", fontName=FONT, fontSize=10.5, leading=17, wordWrap="CJK",
                              spaceAfter=6, alignment=TA_LEFT, splitLongWords=1,
                              bulletFontName=FONT, bulletFontSize=10.5)
        self.base = base
        sizes = {1: 20, 2: 16, 3: 13.5, 4: 12, 5: 11, 6: 10.5}
        self.heading_styles = {
            lvl: ParagraphStyle(f"h{lvl}", parent=base, fontName=FONT_BOLD, fontSize=s, leading=s * 1.4,
                                spaceBefore=s * 0.9 if lvl > 1 else 4, spaceAfter=s * 0.45, keepWithNext=1)
            for lvl, s in sizes.items()
        }
        self.code = ParagraphStyle("code", parent=base, fontSize=9, leading=13.5, backColor=colors.HexColor("#F3F4F6"),
                                   borderPadding=(5, 6, 5, 6), spaceBefore=4, spaceAfter=10)
        self._cache: dict[tuple, ParagraphStyle] = {}

    # ---- 文字 ---------------------------------------------------------------
    def esc(self, text: str) -> str:
        text = "".join(TASK_MARKS.get(ch, ch) for ch in text
                       if ch in "\n\t" or unicodedata.category(ch) not in _INVISIBLE)
        self.chars.update(text)
        return escape(text)

    def style(self, kind: str, indent: float = 0, **extra) -> "ParagraphStyle":
        from reportlab.lib.styles import ParagraphStyle

        key = (kind, indent, tuple(sorted((k, repr(v)) for k, v in extra.items())))
        if key not in self._cache:
            parent = {"body": self.base, "code": self.code}.get(kind) or self.heading_styles[int(kind[1])]
            self._cache[key] = ParagraphStyle(f"{kind}-{len(self._cache)}", parent=parent,
                                              leftIndent=parent.leftIndent + indent,
                                              bulletIndent=max(indent - 14, 0), **extra)
        return self._cache[key]

    def inlines(self, nodes: list[dict]) -> str:
        out: list[str] = []
        plain_so_far = ""
        for i, node in enumerate(nodes):
            t, c = node["t"], node.get("c")
            if t == "Str":
                piece = self.esc(c)
            elif t == "Space":
                piece = " "
            elif t == "SoftBreak":
                piece = soft_break(plain_so_far, inline_text(nodes[i + 1:i + 2]))
            elif t == "LineBreak":
                piece = "<br/>"
            elif t == "Emph":
                piece = f"<i>{self.inlines(c)}</i>"
            elif t == "Strong":
                piece = f"<b>{self.inlines(c)}</b>"
            elif t == "Strikeout":
                piece = f"<strike>{self.inlines(c)}</strike>"
            elif t == "Underline":
                piece = f"<u>{self.inlines(c)}</u>"
            elif t == "Superscript":
                piece = f"<super>{self.inlines(c)}</super>"
            elif t == "Subscript":
                piece = f"<sub>{self.inlines(c)}</sub>"
            elif t == "Code":
                piece = f'<font backColor="#EEF0F3">{self.esc(c[1])}</font>'
            elif t == "Math":
                piece = self.esc(c[1])
            elif t == "RawInline":
                if re.match(r"^<br\s*/?>$", c[1].strip(), re.I):
                    piece = "<br/>"
                else:
                    self.raw += 1
                    piece = self.esc(c[1])  # 原樣顯示，不執行
            elif t == "Link":
                inner = self.inlines(c[1])
                url = c[2][0]
                piece = (f'<a href={quoteattr(url)} color="#1F4FBF"><u>{inner}</u></a>'
                         if re.match(r"^(https?:|mailto:)", url, re.I) else inner)
            elif t == "Image":
                self.images += 1
                alt = inline_text(c[1]) or Path(c[2][0]).name or "圖片"
                piece = f'<font color="#6B7280">[圖片：{self.esc(alt)}]</font>'
            elif t == "Quoted":
                q = ("“", "”") if c[0]["t"] == "DoubleQuote" else ("‘", "’")
                piece = self.esc(q[0]) + self.inlines(c[1]) + self.esc(q[1])
            elif t in ("Span", "Cite", "SmallCaps"):
                piece = self.inlines(c[1] if t != "SmallCaps" else c)
            elif t == "Note":
                piece = f'<font size="8">（註：{self.esc(blocks_text(c))}）</font>'
            else:
                piece = ""
            out.append(piece)
            plain_so_far = (plain_so_far + inline_text([node]))[-2:]
        return "".join(out)

    # ---- 區塊 ---------------------------------------------------------------
    def blocks(self, nodes: list[dict], indent: float = 0, bullet: str | None = None, tone: dict | None = None) -> list:
        from reportlab.platypus import Paragraph
        from reportlab.platypus.flowables import HRFlowable

        tone = tone or {}
        out: list = []
        for node in nodes:
            t, c = node["t"], node.get("c")
            if t in ("Para", "Plain"):
                markup = self.inlines(c)
                if markup.strip() or bullet:
                    extra = {"spaceAfter": 3} if t == "Plain" else {}
                    out.append(Paragraph(markup, self.style("body", indent, **extra, **tone), bulletText=bullet))
                    bullet = None
            elif t == "Header":
                level, _attr, inl = c
                p = Paragraph(self.inlines(inl), self.style(f"h{min(level, 6)}", indent))
                p._documd_outline = (level, inline_text(inl).strip() or "（無標題）")
                self.headings += 1
                out.append(p)
            elif t == "BulletList":
                for item in c:
                    out += self.blocks(item, indent + 16, "•", tone)
            elif t == "OrderedList":
                (start, style, delim), items = c
                for n, item in enumerate(items, start=start):
                    out += self.blocks(item, indent + 20, _list_label(n, style["t"], delim["t"]), tone)
            elif t == "BlockQuote":
                out += self.blocks(c, indent + 14, None, {"textColor": self.colors.HexColor("#4B5563")})
            elif t == "CodeBlock":
                out.append(self._code(c[1], indent))
            elif t == "RawBlock":
                if not c[1].strip().startswith("<!--"):
                    self.raw += 1
                    out.append(self._code(c[1], indent))
            elif t == "HorizontalRule":
                out.append(HRFlowable(width="100%", thickness=0.6, color=self.colors.HexColor("#C7CCD4"),
                                      spaceBefore=6, spaceAfter=10))
            elif t == "Table":
                out.append(self.table(node, indent))
            elif t in ("Div", "Figure"):
                out += self.blocks(c[-1], indent, bullet, tone)
            elif t == "LineBlock":
                out.append(Paragraph("<br/>".join(self.inlines(line) for line in c), self.style("body", indent, **tone)))
            elif t == "DefinitionList":
                for term, defs in c:
                    out.append(Paragraph(f"<b>{self.inlines(term)}</b>", self.style("body", indent)))
                    for d in defs:
                        out += self.blocks(d, indent + 16, None, tone)
            bullet = None if out else bullet
        return out

    def _code(self, text: str, indent: float):
        from reportlab.platypus import Paragraph

        markup = self.esc(text.rstrip("\n").expandtabs(4)).replace(" ", "&nbsp;").replace("\n", "<br/>")
        return Paragraph(markup or "&nbsp;", self.style("code", indent + 6, rightIndent=6))

    def table(self, node: dict, indent: float):
        from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.pdfbase.pdfmetrics import stringWidth
        from reportlab.platypus import Paragraph, Table, TableStyle

        self.tables += 1
        _attr, _cap, colspecs, head, bodies, foot = node["c"]
        rows_nodes = list(head[1])
        for body in bodies:
            rows_nodes += list(body[2]) + list(body[3])
        rows_nodes += list(foot[1])
        n_head = len(head[1])
        ncols = max(len(colspecs), max((sum(cell[3] for cell in r[1]) for r in rows_nodes), default=0))
        if ncols == 0:
            return Paragraph("", self.base)

        size = 9.5 if ncols <= 4 else 9 if ncols <= 6 else 8.5 if ncols <= 8 else 7.5 if ncols <= 11 else 6.5
        pad = 4 if ncols <= 8 else 3
        align_map = {"AlignRight": TA_RIGHT, "AlignCenter": TA_CENTER}
        aligns = [align_map.get(spec[0]["t"], TA_LEFT) for spec in colspecs] + [TA_LEFT] * ncols
        cell_styles = {}

        def cstyle(col: int, is_head: bool):
            key = (col, is_head)
            if key not in cell_styles:
                cell_styles[key] = ParagraphStyle(
                    f"td{self.tables}-{col}-{is_head}", parent=self.base, fontName=FONT_BOLD if is_head else FONT,
                    fontSize=size, leading=size * 1.42, spaceAfter=0, alignment=aligns[col])
            return cell_styles[key]

        data, natural, minimum = [], [0.0] * ncols, [size + 2 * pad] * ncols
        for r, row in enumerate(rows_nodes):
            is_head = r < n_head
            font = FONT_BOLD if is_head else FONT
            cells, col = [], 0
            for cell in row[1]:
                _a, _al, _rs, colspan, blocks = cell
                markup = "<br/>".join(self._cell_markup(b) for b in blocks)
                plain = blocks_text(blocks)
                cells.append(Paragraph(markup, cstyle(col, is_head)))
                if colspan == 1:
                    for line in plain.split("\n") or [""]:
                        natural[col] = max(natural[col], stringWidth(line, font, size) + 2 * pad)
                    longest = max((stringWidth(w, font, size) for w in re.findall(r"[!-~]+", plain)), default=0)
                    minimum[col] = max(minimum[col], min(longest, 70) + 2 * pad)
                cells += [""] * (colspan - 1)
                col += colspan
            data.append(cells + [""] * (ncols - len(cells)))

        widths = _column_widths([max(n, m) for n, m in zip(natural, minimum)], minimum, self.width - indent)

        grey = self.colors.HexColor("#C7CCD4")
        style = [
            ("GRID", (0, 0), (-1, -1), 0.5, grey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), pad), ("RIGHTPADDING", (0, 0), (-1, -1), pad),
            ("TOPPADDING", (0, 0), (-1, -1), pad - 1), ("BOTTOMPADDING", (0, 0), (-1, -1), pad),
        ]
        if n_head:
            style.append(("BACKGROUND", (0, 0), (-1, n_head - 1), self.colors.HexColor("#EDEFF3")))
        for r, row in enumerate(rows_nodes):
            col = 0
            for cell in row[1]:
                if cell[3] > 1:
                    style.append(("SPAN", (col, r), (col + cell[3] - 1, r)))
                col += cell[3]
        table = Table(data, colWidths=widths, repeatRows=n_head, splitByRow=1, splitInRow=1, hAlign="LEFT",
                      style=TableStyle(style), spaceBefore=4, spaceAfter=12)
        if indent:
            from reportlab.platypus import Indenter

            return [Indenter(left=indent), table, Indenter(left=-indent)]
        return table

    def _cell_markup(self, block: dict) -> str:
        if block["t"] in ("Plain", "Para"):
            return self.inlines(block["c"])
        return self.esc(blocks_text([block])).replace("\n", "<br/>")


def _column_widths(natural: list[float], minimum: list[float], avail: float) -> list[float]:
    """欄寬分配：放得下的窄欄用原本闊度，餘下空間按內容長度分給長欄；總寬不超過版心。"""
    n = len(natural)
    if sum(natural) <= avail:
        return natural
    if sum(minimum) >= avail:
        return [avail * m / sum(minimum) for m in minimum]
    widths: list[float | None] = [None] * n
    flexible, remaining = set(range(n)), avail
    while flexible:
        fair = remaining / len(flexible)
        fixed = {c for c in flexible if natural[c] <= fair}
        if not fixed:
            break
        for c in fixed:
            widths[c] = natural[c]
            remaining -= natural[c]
        flexible -= fixed
    if flexible:
        total = sum(natural[c] for c in flexible)
        for c in flexible:
            widths[c] = max(minimum[c], remaining * natural[c] / total)
    out = [float(w) for w in widths]  # type: ignore[arg-type]
    over = sum(out) - avail
    if over > 0.01:  # 最小欄寬令總寬超出：由長欄按比例收窄
        shrinkable = [c for c in range(n) if out[c] > minimum[c]]
        room = sum(out[c] - minimum[c] for c in shrinkable) or 1
        for c in shrinkable:
            out[c] -= over * (out[c] - minimum[c]) / room
    return out


def _list_label(n: int, style: str, delim: str) -> str:
    if style in ("LowerAlpha", "UpperAlpha"):
        label = chr(ord("a") + (n - 1) % 26)
        label = label.upper() if style == "UpperAlpha" else label
    elif style in ("LowerRoman", "UpperRoman"):
        vals = [(10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
        label, m = "", n
        for v, s in vals:
            while m >= v:
                label, m = label + s, m - v
        label = label.upper() if style == "UpperRoman" else label
    else:
        label = str(n)
    return {"OneParen": f"{label})", "TwoParens": f"({label})"}.get(delim, f"{label}.")


def _flatten(items: list) -> list:
    out = []
    for it in items:
        out.extend(it if isinstance(it, list) else [it])
    return out


def md_to_pdf(text: str, stem: str) -> ExportResult:
    cmap = _ensure_fonts()
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate
    from reportlab.platypus.doctemplate import LayoutError

    ast = pandoc_ast(text)
    buf = io.BytesIO()
    margin = 18 * mm
    title = stem[:80]

    class Doc(SimpleDocTemplate):
        _outline_level = -1

        def afterFlowable(self, flowable):
            info = getattr(flowable, "_documd_outline", None)
            if info:
                level = min(info[0] - 1, self._outline_level + 1)
                key = f"h{id(flowable)}"
                self.canv.bookmarkPage(key)
                self.canv.addOutlineEntry(info[1], key, level=level, closed=level >= 1)
                self._outline_level = level

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(FONT, 8)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        canvas.drawString(margin, 10 * mm, title)
        canvas.drawRightString(A4[0] - margin, 10 * mm, f"第 {doc.page} 頁")
        canvas.restoreState()

    doc = Doc(buf, pagesize=A4, leftMargin=margin, rightMargin=margin, topMargin=margin, bottomMargin=20 * mm,
              title=title, author="", subject="", creator="DocuMD 文件雙向轉檔", invariant=1)
    renderer = _Renderer(doc.width - 12)  # Frame 左右各有 6pt 內距
    renderer.esc(title)
    story = _flatten(renderer.blocks(ast["blocks"]))
    if not story:
        raise ConversionError("EMPTY_FILE", "Markdown 沒有可顯示的內容，未產生 PDF。")
    try:
        doc.build(story, onFirstPage=footer, onLaterPages=footer)
    except LayoutError as exc:
        raise ConversionError("PDF_LAYOUT", f"PDF 排版失敗（{exc}），未產生檔案。") from None

    result = ExportResult(buf.getvalue(), stem + ".pdf", "pdf", MIME["pdf"])
    missing = sorted({ch for ch in renderer.chars if not ch.isspace() and ord(ch) not in cmap})
    if missing:
        shown = " ".join(missing[:30]) + (" …" if len(missing) > 30 else "")
        result.warnings.append(
            f"有 {len(missing)} 種字元不在內嵌字型（Noto Sans HK）內，PDF 中會顯示為空白或方格：{shown}"
        )
    if renderer.images:
        result.warnings.append(f"有 {renderer.images} 張圖片沒有載入（工具不讀取網上或本機圖片），PDF 內只顯示說明文字。")
    if renderer.raw:
        result.warnings.append(f"有 {renderer.raw} 段 HTML 原始碼，PDF 內按原文顯示，不會執行。")
    result.stats = {"pages": doc.page, "headings": renderer.headings, "tables": renderer.tables,
                    "missing_glyphs": len(missing)}
    return result
