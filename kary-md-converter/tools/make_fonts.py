"""重新產生 fonts/NotoSansHK-Regular.ttf 及 -Bold.ttf（開發用，KARY 日常使用不需要）。

來源：Google Fonts（SIL OFL 1.1）NotoSansHK[wght].ttf 可變字型 → fontTools 轉為 400 / 700 靜態字型。
reportlab 只支援 TrueType（glyf）字型，所以用 Google Fonts 的 TTF 版本，而不是 Noto CJK 的 OTF/CFF 版本。

執行（需要上網及 fonttools）：.venv/bin/python tools/make_fonts.py
"""

from __future__ import annotations

import hashlib
import io
import urllib.request
from pathlib import Path

from fontTools.ttLib import TTFont
from fontTools.varLib import instancer

SOURCE = "https://raw.githubusercontent.com/google/fonts/main/ofl/notosanshk/NotoSansHK%5Bwght%5D.ttf"
LICENSE = "https://raw.githubusercontent.com/google/fonts/main/ofl/notosanshk/OFL.txt"
SOURCE_SHA256 = "76098ee78ec234cd4f8c950742b3f766fea2f8b43d5180d901048f4fc86c6849"  # 2026-11-30 取得的版本
OUT = Path(__file__).resolve().parents[1] / "fonts"


def main() -> None:
    raw = urllib.request.urlopen(SOURCE, timeout=60).read()
    digest = hashlib.sha256(raw).hexdigest()
    if digest != SOURCE_SHA256:
        print(f"注意：上游字型已更新（sha256 {digest}），請重新跑 PDF 驗收測試。")
    OUT.mkdir(exist_ok=True)
    for weight, style in ((400, "Regular"), (700, "Bold")):
        font = instancer.instantiateVariableFont(TTFont(io.BytesIO(raw)), {"wght": weight}, updateFontNames=False)
        for rec in font["name"].names:
            if rec.nameID in (2, 17):
                rec.string = style
            elif rec.nameID == 4:
                rec.string = f"Noto Sans HK {style}"
            elif rec.nameID == 6:
                rec.string = f"NotoSansHK-{style}"
        font.save(OUT / f"NotoSansHK-{style}.ttf")
    (OUT / "OFL.txt").write_bytes(urllib.request.urlopen(LICENSE, timeout=60).read())
    print("已產生", ", ".join(p.name for p in sorted(OUT.iterdir())))


if __name__ == "__main__":
    main()
