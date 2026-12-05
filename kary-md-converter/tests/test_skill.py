"""Claude Skill（.claude/skills/kary-md-converter）驗收：SKILL.md 格式 + scripts/convert.py 六條路徑。

兩個引擎都測：lite（Claude.ai 沙盒用）及 repo（沿用本專案核心引擎）。
執行：.venv/bin/python -m pytest -q tests/test_skill.py
"""

from __future__ import annotations

import io
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest
import yaml

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT.parent / ".claude" / "skills" / "kary-md-converter"
SCRIPT = SKILL / "scripts" / "convert.py"
FIX = Path(__file__).parent / "fixtures"
SPEC_FIELDS = {"name", "description", "license", "compatibility", "metadata", "allowed-tools"}


# ---------------------------------------------------------------- SKILL.md

def frontmatter() -> tuple[dict, str]:
    text = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    m = re.match(r"^---\n(.*?)\n---\n(.*)$", text, re.S)
    assert m, "SKILL.md 必須以 YAML frontmatter 開頭"
    return yaml.safe_load(m.group(1)), m.group(2)


def test_skill_md_frontmatter_follows_agent_skills_spec():
    meta, body = frontmatter()
    lines = (SKILL / "SKILL.md").read_text(encoding="utf-8").count("\n") + 1
    assert lines <= 500, lines
    assert set(meta) <= SPEC_FIELDS, set(meta) - SPEC_FIELDS           # 只用規格定義的欄位
    assert set(meta) == {"name", "description", "compatibility", "allowed-tools"}
    name = meta["name"]
    assert name == SKILL.name and len(name) <= 64
    assert re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", name)
    assert "anthropic" not in name and "claude" not in name           # Claude 平台保留字
    for key in ("description", "compatibility", "allowed-tools"):
        assert isinstance(meta[key], str) and meta[key].strip()
    assert len(meta["description"]) <= 1024 and len(meta["compatibility"]) <= 500
    assert not re.search(r"<[^>]+>", meta["description"])             # 不可含 XML 標籤
    for kw in ["PDF", "Word", "Excel", "Markdown", "KARY 轉檔", "轉 Markdown", "MD 轉"]:
        assert kw in meta["description"], kw
    for ref in ["scripts/convert.py", "reference.md"]:
        assert ref in body and (SKILL / ref).exists()


def test_skill_zip_layout():
    subprocess.run([sys.executable, str(ROOT / "tools" / "build_skill_zip.py")], check=True, capture_output=True)
    with zipfile.ZipFile(ROOT / "dist" / "kary-md-converter.zip") as zf:
        names = zf.namelist()
    assert all(n.startswith("kary-md-converter/") for n in names)
    assert {"kary-md-converter/SKILL.md", "kary-md-converter/scripts/convert.py", "kary-md-converter/scripts/kary_lite.py",
            "kary-md-converter/reference.md", "kary-md-converter/assets/fonts/NotoSansHK-Regular.ttf"} <= set(names)
    assert not any("__pycache__" in n for n in names)


# ---------------------------------------------------------------- convert.py

def convert(tmp: Path, name: str, *args: str, engine: str) -> tuple[int, dict]:
    p = subprocess.run([sys.executable, str(SCRIPT), str(FIX / name), "--out", str(tmp), "--engine", engine, *args],
                       capture_output=True, text=True, encoding="utf-8")
    return p.returncode, json.loads(p.stdout.strip().splitlines()[-1])


ENGINES = ["lite", "repo"]


@pytest.mark.parametrize("engine", ENGINES)
def test_pdf_to_md(tmp_path, engine):
    code, r = convert(tmp_path, "繁中報告.pdf", engine=engine)
    assert code == 0 and r["engine"] == engine
    md = Path(r["output"]).read_text(encoding="utf-8")
    for phrase in ["屈臣氏門市推廣報告", "港幣（HK$）", "滿三百元減三十元"]:
        assert phrase in md
    assert len(r["summary"]) <= 5


@pytest.mark.parametrize("engine", ENGINES)
def test_scanned_pdf_needs_ocr_and_writes_nothing(tmp_path, engine):
    code, r = convert(tmp_path, "掃描文件.pdf", engine=engine)
    assert code == 3 and r["code"] == "NO_TEXT" and "可能需要 OCR" in r["message"]
    assert list(tmp_path.iterdir()) == []


@pytest.mark.parametrize("engine", ENGINES)
def test_partially_scanned_pdf_warns_pages(tmp_path, engine):
    code, r = convert(tmp_path, "混合_部分掃描.pdf", engine=engine)
    assert code == 0 and any("可能需要 OCR" in w for w in r["warnings"])


@pytest.mark.parametrize("engine", ENGINES)
def test_docx_to_md(tmp_path, engine):
    code, r = convert(tmp_path, "門市推廣表.docx", engine=engine)
    md = Path(r["output"]).read_text(encoding="utf-8")
    assert code == 0 and md.startswith("# 推廣員排班及門市目標")
    assert "| 沙田新城市廣場 | 陳小姐 | 2026-12-01 | 18,000 | 週年慶 |" in md
    assert md.count("40,300") == 1                                   # 合併儲存格不重覆


@pytest.mark.parametrize("engine", ENGINES)
def test_xlsx_to_md(tmp_path, engine):
    code, r = convert(tmp_path, "銷售明細_多工作表.xlsx", engine=engine)
    md = Path(r["output"]).read_text(encoding="utf-8")
    assert code == 0
    assert re.findall(r"^## (.+)$", md, re.M) == ["銷售明細", "門店清單", "空白表"]
    assert "| 2026-11-02 | 沙田 | WT-1001 | 12 | 1580.5 | 推廣期 |" in md
    for artefact in ["NaN", "Unnamed", "12.0", "00:00:00", "None"]:
        assert artefact not in md


@pytest.mark.parametrize("engine", ENGINES)
def test_xlsx_formulas_not_recalculated(tmp_path, engine):
    code, r = convert(tmp_path, "公式未重算.xlsx", engine=engine)
    assert code == 0 and any("公式" in w for w in r["warnings"])


def _pdf_text(path: Path) -> tuple[str, int, list]:
    import pdfplumber

    with pdfplumber.open(path) as pdf:
        overflow = [(i, c["text"]) for i, pg in enumerate(pdf.pages) for c in pg.chars if c["x1"] > pg.width + 0.5]
        return "\n".join(pg.extract_text() or "" for pg in pdf.pages), len(pdf.pages), overflow


@pytest.mark.parametrize("engine", ENGINES)
def test_md_to_pdf_chinese_and_long_table(tmp_path, engine):
    code, r = convert(tmp_path, "兩個表格.md", "--to", "pdf", engine=engine)
    assert code == 0
    text, _, overflow = _pdf_text(Path(r["output"]))
    for s in ["十二月推廣計劃", "嘅", "咗", "㗎", "00123", "沙田新城市廣場"]:
        assert s in text, s
    assert overflow == []
    from pypdf import PdfReader

    fonts = {str(f) for pg in PdfReader(r["output"]).pages for f in (pg["/Resources"].get("/Font") or {}).values()
             for f in [f.get_object().get("/BaseFont")]}
    assert any("NotoSansHK" in f for f in fonts), fonts               # 內嵌繁中字型（不會變方格）

    code, r = convert(tmp_path, "長表格.md", "--to", "pdf", engine=engine)
    text, pages, overflow = _pdf_text(Path(r["output"]))
    rows = [ln for ln in (FIX / "長表格.md").read_text(encoding="utf-8").splitlines() if ln.startswith("|")]
    last_first_cell = rows[-1].strip("|").split("|")[0].strip()
    assert code == 0 and pages > 1 and overflow == []                # 長表格分頁、不裁切
    assert last_first_cell in text


@pytest.mark.parametrize("engine", ENGINES)
def test_md_to_docx_editable(tmp_path, engine):
    import docx

    code, r = convert(tmp_path, "兩個表格.md", "--to", "docx", engine=engine)
    d = docx.Document(r["output"])
    styles = [p.style.name for p in d.paragraphs]
    assert code == 0
    assert any(s.startswith("Heading 1") for s in styles) and any(s.startswith("Heading 2") for s in styles)
    assert len(d.tables) == 2 and d.tables[0].cell(1, 0).text == "00123"
    assert any("List" in s or "Compact" in s for s in styles) or any(p._p.pPr is not None and p._p.pPr.numPr is not None for p in d.paragraphs)


@pytest.mark.parametrize("engine", ENGINES)
def test_md_to_xlsx_text_cells(tmp_path, engine):
    code, r = convert(tmp_path, "兩個表格.md", "--to", "xlsx", engine=engine)
    wb = openpyxl.load_workbook(r["output"])
    assert code == 0 and wb.sheetnames == ["門市目標", "推廣員更表"]
    ws = wb["門市目標"]
    assert ws["A2"].value == "00123" and ws["A2"].data_type == "s"
    assert ws["D2"].value == "=1+1" and ws["D2"].data_type == "s"   # 不會當作公式
    raw = zipfile.ZipFile(r["output"]).read("xl/worksheets/sheet1.xml")
    assert b"<f>" not in raw
    assert ws["E4"].value == "A|B 組合"


@pytest.mark.parametrize("engine", ENGINES)
def test_md_without_table_no_xlsx(tmp_path, engine):
    code, r = convert(tmp_path, "沒有表格.md", "--to", "xlsx", engine=engine)
    assert code == 4 and r["code"] == "NO_TABLE" and list(tmp_path.iterdir()) == []


@pytest.mark.parametrize("engine", ENGINES)
def test_sheet_names_fixed(tmp_path, engine):
    src = tmp_path / "src"
    src.mkdir()
    md = "| a | b |\n|---|---|\n| 1 | 2 |\n\n## 門市/目標:12月\n\n| a |\n|---|\n| x |\n\n## 門市/目標:12月\n\n| a |\n|---|\n| y |\n"
    (src / "名稱.md").write_text(md, encoding="utf-8")
    p = subprocess.run([sys.executable, str(SCRIPT), str(src / "名稱.md"), "--to", "xlsx", "--out", str(tmp_path / "o"), "--engine", engine],
                       capture_output=True, text=True, encoding="utf-8")
    r = json.loads(p.stdout.strip().splitlines()[-1])
    assert openpyxl.load_workbook(r["output"]).sheetnames == ["Table_01", "門市_目標_12月", "門市_目標_12月 (2)"]
    assert len(r["warnings"]) == 2


def test_routes_and_no_overwrite(tmp_path):
    code, r = convert(tmp_path, "兩個表格.md", engine="lite")
    assert code == 2 and "--to" in r["message"]                        # MD 必須指定格式
    code, r = convert(tmp_path, "繁中報告.pdf", "--to", "docx", engine="lite")
    assert code == 2 and "不做 PDF、DOCX、XLSX 之間直接互轉" in r["message"]
    _, a = convert(tmp_path, "沒有表格.md", "--to", "docx", engine="lite")
    _, b = convert(tmp_path, "沒有表格.md", "--to", "docx", engine="lite")
    assert Path(a["output"]).name == "沒有表格.docx" and Path(b["output"]).name == "沒有表格 (1).docx"


def test_auto_engine_prefers_repo(tmp_path):
    code, r = convert(tmp_path, "繁中報告.pdf", engine="auto")
    assert code == 0 and r["engine"] == "repo"


# ---------------------------------------------------------------- 精簡引擎回歸測試（Codex review）

def _lite():
    sys.path.insert(0, str(SKILL / "scripts"))
    import kary_lite

    return kary_lite


def test_lite_docx_keeps_hyperlink_text():
    import docx
    from docx.oxml import OxmlElement

    d = docx.Document()
    p = d.add_paragraph("網店：")
    h, r, t = OxmlElement("w:hyperlink"), OxmlElement("w:r"), OxmlElement("w:t")
    t.text = "屈臣氏網上商店"
    r.append(t)
    h.append(r)
    p._p.append(h)
    d.add_paragraph()._p.append(h.__copy__())        # 整段只有超連結
    buf = io.BytesIO()
    d.save(buf)
    md = _lite().convert(buf.getvalue(), "連結.docx", "md").data.decode("utf-8")
    assert md.splitlines()[0] == "網店：屈臣氏網上商店" and md.count("屈臣氏網上商店") == 2


def test_lite_pdf_splits_cell_taller_than_page():
    md = "| 項目 | 備註 |\n|---|---|\n| 1 | " + "很長的備註文字。" * 2500 + " |\n"
    r = _lite().convert(md.encode("utf-8"), "長備註.md", "pdf")
    assert r.data.startswith(b"%PDF-") and r.stats["pages"] > 1
