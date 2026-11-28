"""產生驗收用測試檔（開發用，KARY 日常使用不需要執行）。

需要：python-docx、openpyxl、pillow、LibreOffice（soffice）、文泉驛正黑字型。
執行：.venv/bin/python tests/make_fixtures.py
"""

from __future__ import annotations

import datetime as dt
import shutil
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Pt
from openpyxl import Workbook
from PIL import Image, ImageDraw, ImageFilter, ImageFont

OUT = Path(__file__).parent / "fixtures"
CJK_FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"


def _soffice(src: Path, fmt: str, outdir: Path) -> Path:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise SystemExit("需要 LibreOffice (soffice) 來產生測試檔")
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run(
            [exe, f"-env:UserInstallation=file://{profile}", "--headless",
             "--convert-to", fmt, "--outdir", str(outdir), str(src)],
            check=True, capture_output=True, timeout=180,
        )
    return outdir / (src.stem + "." + fmt.split(":")[0])


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _set_cjk_font(doc: Document) -> None:
    """正文及標題統一用文泉驛正黑，避免 LibreOffice 以後備字型排版（會令 PDF 內文字次序錯亂）。"""
    doc.styles["Normal"].font.size = Pt(11)
    for name in ("Normal", "Heading 1", "Heading 2", "Title"):
        style = doc.styles[name]
        style.font.name = "WenQuanYi Zen Hei"
        rfonts = style.element.get_or_add_rPr().find(W + "rFonts")
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            rfonts.attrib.pop(W + attr, None)
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            rfonts.set(W + attr, "WenQuanYi Zen Hei")


def make_text_pdf() -> None:
    """Word 文件經 LibreOffice 匯出 PDF（模擬「另存為 PDF」）。兩頁、繁中。"""
    doc = Document()
    _set_cjk_font(doc)
    doc.add_heading("2026年11月 屈臣氏門市推廣報告", level=1)
    doc.add_paragraph("本報告整理沙田、荃灣及將軍澳三間門市的推廣活動成效，金額以港幣（HK$）計算。")
    doc.add_paragraph("重點：沙田新城市廣場店本月淨銷售額較上月上升百分之十二；荃灣店因缺貨影響，護膚系列銷售下跌。")
    p = doc.add_paragraph("跟進事項：請區域經理於十二月五日前確認推廣員更表。")
    p.add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("第二頁：松本清合作檔期", level=2)
    doc.add_paragraph("松本清旺角店的聯合推廣檔期為十二月一日至十二月十四日，期間提供滿三百元減三十元優惠。")
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "繁中報告.docx"
        doc.save(src)
        pdf = _soffice(src, "pdf", Path(tmp))
        shutil.copy(pdf, OUT / "繁中報告.pdf")


def make_docx_with_table() -> None:
    doc = Document()
    _set_cjk_font(doc)
    doc.add_heading("推廣員排班及門市目標", level=1)
    doc.add_paragraph("以下為十二月第一週安排，空白代表未編更。")
    rows = [
        ("門市", "推廣員", "日期", "目標銷售額 (HK$)", "備註"),
        ("沙田新城市廣場", "陳小姐", "2026-12-01", "18,000", "週年慶"),
        ("荃灣廣場", "", "2026-12-02", "12,500", ""),
        ("將軍澳東港城", "李先生", "2026-12-03", "9,800", "新品試用"),
    ]
    table = doc.add_table(rows=len(rows) + 1, cols=5)
    table.style = "Table Grid"
    for r, values in enumerate(rows):
        for c, value in enumerate(values):
            table.cell(r, c).text = value
    merged = table.cell(len(rows), 0).merge(table.cell(len(rows), 2))
    merged.text = "合計（三間門市）"
    table.cell(len(rows), 3).text = "40,300"
    doc.add_paragraph("如需調更，請於 WhatsApp 群組通知。")
    doc.save(OUT / "門市推廣表.docx")


def make_multisheet_xlsx() -> None:
    """三個工作表：一般明細（含空白、日期、公式）、表頭有空格及重覆欄名、全空工作表。

    先用 openpyxl 建立，再經 LibreOffice 另存，讓公式帶有已計算數值（等同 Excel 存檔後的狀態）。
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "銷售明細"
    ws.append(["日期", "門市", "SKU", "件數", "淨銷售額", "備註"])
    ws.append([dt.date(2026, 11, 2), "沙田", "WT-1001", 12, 1580.5, "推廣期"])
    ws.append([dt.date(2026, 11, 2), "荃灣", "WT-1001", None, 0, "缺貨"])
    ws.append([dt.date(2026, 11, 3), "將軍澳", "MK-2002", 7, 920, None])
    ws.append([None, None, None, None, None, None])
    ws.append([dt.date(2026, 11, 4), "旺角", "MK-2002", 3, None, "待補數"])
    ws.append(["合計", None, None, "=SUM(D2:D6)", "=SUM(E2:E6)", None])
    for row in ws.iter_rows(min_row=2, max_row=6, max_col=1):
        row[0].number_format = "yyyy-mm-dd"

    ws2 = wb.create_sheet("門店清單")
    ws2.append(["門店編號", "", "數量", "數量"])
    ws2.append(["S001", "沙田新城市廣場", 10, 12])
    ws2.append(["S002", "荃灣廣場", None, 8])

    wb.create_sheet("空白表")

    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw" / "銷售明細_多工作表.xlsx"
        raw.parent.mkdir()
        wb.save(raw)
        out = _soffice(raw, "xlsx:Calc MS Excel 2007 XML", Path(tmp))
        shutil.copy(out, OUT / "銷售明細_多工作表.xlsx")

    # 未經 Excel 重算的版本：公式沒有快取值（某些系統匯出的檔案會這樣）
    wb.save(OUT / "公式未重算.xlsx")


def _scan_page(lines: list[str]) -> Image.Image:
    font = ImageFont.truetype(CJK_FONT, 44)
    img = Image.new("L", (1654, 2339), 248)  # A4 @ 200 dpi
    draw = ImageDraw.Draw(img)
    y = 180
    for line in lines:
        draw.text((150, y), line, fill=30, font=font)
        y += 90
    img = img.rotate(0.6, fillcolor=248).filter(ImageFilter.GaussianBlur(0.8))
    return img.convert("RGB")


def make_scanned_pdf() -> None:
    page1 = _scan_page(["屈臣氏 荃灣廣場店", "收貨單 No. 2026-1128", "WT-1001 護膚精華 x 24", "簽收：________"])
    page2 = _scan_page(["第二頁", "此頁為掃描影像，沒有文字層。"])
    page1.save(OUT / "掃描文件.pdf", save_all=True, append_images=[page2], resolution=200)


def make_mixed_pdf() -> None:
    """第 1 頁有文字層、第 2 頁是掃描影像：用來驗證逐頁提示。"""
    doc = Document()
    _set_cjk_font(doc)
    doc.add_paragraph("第一頁：月結對數摘要，本頁有文字層。")
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "text.docx"
        doc.save(src)
        text_pdf = _soffice(src, "pdf", Path(tmp))
        scan = Path(tmp) / "scan.pdf"
        _scan_page(["第二頁：掃描簽收單"]).save(scan, resolution=200)
        from pypdf import PdfReader, PdfWriter  # 只在產生測試檔時需要

        writer = PdfWriter()
        for f in (text_pdf, scan):
            for page in PdfReader(f).pages:
                writer.add_page(page)
        with open(OUT / "混合_部分掃描.pdf", "wb") as fh:
            writer.write(fh)


def make_encrypted_pdf() -> None:
    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter()
    for page in PdfReader(OUT / "繁中報告.pdf").pages:
        writer.add_page(page)
    writer.encrypt("1234")
    with open(OUT / "加密_密碼1234.pdf", "wb") as fh:
        writer.write(fh)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    make_text_pdf()
    make_docx_with_table()
    make_multisheet_xlsx()
    make_scanned_pdf()
    make_mixed_pdf()
    make_encrypted_pdf()
    for f in sorted(OUT.iterdir()):
        print(f"{f.name}\t{f.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()
