#!/usr/bin/env python3
"""KARY 轉檔：六條路徑的命令列入口（Claude.ai 對話、Claude Project、Claude Code 共用）。

用法：
  python3 scripts/convert.py <輸入檔> [--to md|pdf|docx|xlsx] [--out <資料夾>] [--engine auto|repo|lite]

  PDF／DOCX／XLSX → 只可 --to md（可省略）
  MD → --to pdf | docx | xlsx（必須指定）

引擎：
  repo  沿用 kary-md-converter 的核心引擎（MarkItDown + Pandoc），在 repo 內用 Claude Code 時自動採用
  lite  scripts/kary_lite.py（pdfplumber、python-docx、openpyxl、reportlab），Claude.ai 沙盒用
  auto  先試 repo，失敗才用 lite（預設）

輸出：stdout 最後一行是 JSON（ok、output、warnings、stats…）。
結束碼：0 成功；2 輸入／路徑錯誤；3 掃描 PDF（可能需要 OCR）；4 MD 沒有表格；1 其他錯誤。
不會覆寫現有檔案：同名時自動加 (1)、(2)…
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

ROUTES = {".pdf": ["md"], ".docx": ["md"], ".xlsx": ["md"], ".md": ["pdf", "docx", "xlsx"], ".markdown": ["pdf", "docx", "xlsx"]}
LABEL = {"md": "Markdown", "pdf": "PDF", "docx": "Word", "xlsx": "Excel"}
SOURCE_MAX, MD_MAX = 50 * 1024 * 1024, 5 * 1024 * 1024
EXIT = {"NO_TEXT": 3, "NO_TABLE": 4, "UNSUPPORTED": 2, "BAD_TARGET": 2, "EMPTY_FILE": 2, "TOO_LARGE": 2, "NOT_FOUND": 2}
LEGACY = {
    ".doc": "舊版 Word（.doc）暫不支援，請在 Word「另存新檔」為 .docx 再轉換。",
    ".xls": "舊版 Excel（.xls）暫不支援，請在 Excel「另存新檔」為 .xlsx 再轉換。",
    ".xlsm": "含巨集的 Excel（.xlsm）暫不支援，請另存為 .xlsx 再轉換。",
    ".txt": "文字檔請先把副檔名改為 .md（內容須為 Markdown、UTF-8 編碼）。",
}


class Fail(Exception):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code, self.message = code, message


def find_repo_engine() -> Path | None:
    env = os.environ.get("KARY_ENGINE_DIR")
    if env and (Path(env) / "app.py").exists():
        return Path(env)
    for parent in HERE.parents:
        cand = parent / "kary-md-converter"
        if (cand / "app.py").exists() and (cand / "md_export.py").exists():
            return cand
    return None


def run_repo(engine: Path, data: bytes, name: str, target: str) -> dict:
    sys.path.insert(0, str(engine))
    import app  # noqa: E402  （repo 引擎：缺 MarkItDown／Pandoc 時 import 或 capabilities 會失敗）
    from errors import ConversionError

    try:
        body = app.convert(data, name, target)
    except ConversionError as exc:
        raise Fail(exc.code, exc.message) from None
    if target == "md":
        return {"bytes": body["markdown"].encode("utf-8"), "filename": body["output_filename"],
                "warnings": body.get("warnings", []), "stats": body.get("stats", {})}
    return {"bytes": base64.b64decode(body["file_b64"]), "filename": body["output_filename"],
            "warnings": body.get("warnings", []), "stats": body.get("stats", {})}


def run_lite(data: bytes, name: str, target: str) -> dict:
    import kary_lite

    try:
        r = kary_lite.convert(data, name, target)
    except kary_lite.ConversionError as exc:
        raise Fail(exc.code, exc.message) from None
    return {"bytes": r.data, "filename": r.filename, "warnings": r.warnings, "stats": r.stats}


def unique_path(folder: Path, filename: str) -> Path:
    p = folder / filename
    n = 1
    while p.exists():
        p = folder / f"{Path(filename).stem} ({n}){Path(filename).suffix}"
        n += 1
    return p


def summary(src: str, out: Path | None, target: str, stats: dict, warnings: list[str]) -> list[str]:
    lines = [f"已轉換：{src} → {out.name}" if out else f"未產生檔案：{src}"]
    s = []
    if stats.get("pages"):
        s.append(f"{stats['pages']} 頁")
    if stats.get("sheet_names"):
        s.append(f"{len(stats['sheet_names'])} 個工作表：{'、'.join(stats['sheet_names'])}")
    if target == "docx" or stats.get("headings") is not None:
        s.append(f"{stats.get('headings', 0)} 個標題 · {stats.get('tables', 0)} 個表格")
    if s:
        lines.append(" · ".join(s))
    lines += [f"提示：{w}" for w in warnings[:2]]
    if len(warnings) > 2:
        lines.append(f"另有 {len(warnings) - 2} 項提示")
    lines.append("提醒：雙向轉檔不等於無損還原。")
    return lines[:5]


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="KARY 六條路徑轉檔")
    ap.add_argument("input")
    ap.add_argument("--to", choices=["md", "pdf", "docx", "xlsx"])
    ap.add_argument("--out", help="輸出資料夾（預設：輸入檔所在資料夾）")
    ap.add_argument("--engine", choices=["auto", "repo", "lite"], default="auto")
    ap.add_argument("--no-reexec", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args(argv)

    src = Path(a.input)
    result: dict = {"ok": False, "input": str(src), "target": a.to}
    try:
        if not src.is_file():
            raise Fail("NOT_FOUND", f"找不到檔案：{src}")
        ext = src.suffix.lower()
        if ext not in ROUTES:
            raise Fail("UNSUPPORTED", LEGACY.get(ext, f"不支援「{ext or '無副檔名'}」。只接受 PDF、DOCX、XLSX 或 Markdown（.md）。"))
        target = a.to or (ROUTES[ext][0] if len(ROUTES[ext]) == 1 else None)
        if target is None:
            raise Fail("BAD_TARGET", "Markdown 檔要指定輸出格式：--to pdf、--to docx 或 --to xlsx。")
        if target not in ROUTES[ext]:
            allowed = "、".join(LABEL[t] for t in ROUTES[ext])
            raise Fail("BAD_TARGET", f"{ext[1:].upper()} 只可以轉成 {allowed}（不做 PDF、DOCX、XLSX 之間直接互轉）。")
        result["target"] = target
        data = src.read_bytes()
        if not data:
            raise Fail("EMPTY_FILE", "檔案是空的（0 bytes）。")
        limit = MD_MAX if ext in (".md", ".markdown") else SOURCE_MAX
        if len(data) > limit:
            raise Fail("TOO_LARGE", f"檔案超過 {limit // 1048576} MB 上限。")

        engine_dir = find_repo_engine() if a.engine in ("auto", "repo") else None
        out = None
        if engine_dir is not None:
            try:
                out = run_repo(engine_dir, data, src.name, target)
                result["engine"] = "repo"
            except (ImportError, Fail) as exc:
                if isinstance(exc, Fail) and exc.code != "MISSING_DEPENDENCY":
                    raise
                venv_py = engine_dir / ".venv" / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
                if venv_py.exists() and not a.no_reexec and Path(sys.prefix).resolve() != (engine_dir / ".venv").resolve():
                    cmd = [str(venv_py), __file__, str(src), "--to", target, "--engine", a.engine, "--no-reexec"]
                    if a.out:
                        cmd += ["--out", a.out]
                    return subprocess.call(cmd)
                if a.engine == "repo":
                    raise Fail("MISSING_DEPENDENCY", f"repo 引擎未能載入（{getattr(exc, 'message', exc)}）。請先執行 kary-md-converter 的啟動檔安裝依賴，或改用 --engine lite。")
        elif a.engine == "repo":
            raise Fail("MISSING_DEPENDENCY", "找不到 kary-md-converter 資料夾；可設定 KARY_ENGINE_DIR，或改用 --engine lite。")
        if out is None:
            out = run_lite(data, src.name, target)
            result["engine"] = "lite"

        folder = Path(a.out) if a.out else src.parent
        folder.mkdir(parents=True, exist_ok=True)
        dest = unique_path(folder, out["filename"])
        dest.write_bytes(out["bytes"])
        result.update(ok=True, output=str(dest), bytes=len(out["bytes"]), warnings=out["warnings"], stats=out["stats"],
                      summary=summary(src.name, dest, target, out["stats"], out["warnings"]))
        code = 0
    except Fail as exc:
        result.update(code=exc.code, message=exc.message, summary=[f"未產生檔案：{src.name}", exc.message])
        code = EXIT.get(exc.code, 1)
    print("\n".join(result["summary"]))
    print(json.dumps(result, ensure_ascii=False, default=str))
    return code


if __name__ == "__main__":
    sys.exit(main())
