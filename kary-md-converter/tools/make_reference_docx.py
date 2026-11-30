"""產生 assets/reference.docx（開發用）：Pandoc 預設樣式 + 表格框線 + 繁中字型。

執行：.venv/bin/python tools/make_reference_docx.py
"""

from __future__ import annotations

import io
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from md_export import REFERENCE_DOCX, pandoc_path  # noqa: E402

EAST_ASIA_FONT = "Microsoft JhengHei"  # 微軟正黑體；Mac 版 Word 會自動用相近字型代替


def main() -> None:
    raw = subprocess.run([pandoc_path(), "--print-default-data-file", "reference.docx"],
                         check=True, capture_output=True).stdout
    doc = Document(io.BytesIO(raw))

    for style in doc.styles:
        rpr = style.element.find(qn("w:rPr"))
        if style.name in ("Normal", "Title", "Subtitle") or style.name.startswith("Heading"):
            rpr = style.element.get_or_add_rPr()
        if rpr is None:
            continue
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.attrib.pop(qn("w:eastAsiaTheme"), None)
        rfonts.set(qn("w:eastAsia"), EAST_ASIA_FONT)

    table = doc.styles["Table"].element
    tblpr = table.find(qn("w:tblPr"))
    if tblpr is None:
        tblpr = OxmlElement("w:tblPr")
        table.append(tblpr)
    for old in tblpr.findall(qn("w:tblBorders")):
        tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "BFC4CC")
        borders.append(el)
    tblpr.append(borders)

    REFERENCE_DOCX.parent.mkdir(exist_ok=True)
    doc.save(REFERENCE_DOCX)
    print(f"已產生 {REFERENCE_DOCX}")


if __name__ == "__main__":
    main()
