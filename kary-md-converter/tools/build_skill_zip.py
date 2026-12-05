"""打包 Claude Skill：.claude/skills/kary-md-converter → dist/kary-md-converter.zip（開發用）。

zip 第一層是 kary-md-converter/ 資料夾（Claude.ai 上載要求）；不包括 __pycache__。
執行：.venv/bin/python tools/build_skill_zip.py
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT.parent / ".claude" / "skills" / "kary-md-converter"
OUT = ROOT / "dist" / "kary-md-converter.zip"


def main() -> int:
    if not (SKILL / "SKILL.md").exists():
        print(f"找不到 {SKILL / 'SKILL.md'}")
        return 1
    OUT.parent.mkdir(exist_ok=True)
    files = sorted(p for p in SKILL.rglob("*") if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".pyc")
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for p in files:
            zf.write(p, Path("kary-md-converter") / p.relative_to(SKILL))
    print(f"已輸出 {OUT}（{OUT.stat().st_size / 1048576:.1f} MB，{len(files)} 個檔案）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
