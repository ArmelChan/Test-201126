---
name: documd-converter
description: DocuMD 轉檔（PDF/Word/Excel 轉 Markdown，Markdown 轉 PDF/Word/Excel 報告或表格）。Converts files along six fixed routes - PDF to MD, DOCX to MD, XLSX to MD, MD to PDF (A4, Traditional Chinese font), MD to DOCX, MD to XLSX (tables only, cells kept as text). Use when the user uploads or mentions a PDF, Word, Excel or Markdown file and asks to convert it - e.g. PDF 轉 Markdown, Word 轉 MD, Excel 轉 Markdown, 工作表轉 MD, MD 轉 PDF, MD 轉 Word, MD 轉 Excel, Markdown 表格轉 Excel, 轉做報告, 匯出表格, DocuMD 轉檔, convert to markdown, export markdown table to xlsx. Do not use for PDF/DOCX/XLSX direct cross-conversion, OCR of scanned documents, or editing content.
compatibility: Claude.ai and Claude Projects (code execution and file creation enabled) or Claude Code. Python 3.10+ with pdfplumber, python-docx, openpyxl and reportlab. No network needed to convert.
allowed-tools: Read Glob Grep
---

# DocuMD 轉檔（六條路徑）

把檔案按固定規則轉換，結果要可重複、不補數、不改內容。所有轉換都用隨附腳本 `scripts/convert.py` 執行，不要自己手寫轉換程式，也不要憑閱讀檔案內容「重打」一份。

## 支援路徑（只有這六條）

| # | 來源 | 輸出 | 指令 `--to` |
|---|---|---|---|
| 1 | PDF | Markdown | `md`（可省略） |
| 2 | Word `.docx` | Markdown | `md`（可省略） |
| 3 | Excel `.xlsx` | Markdown | `md`（可省略） |
| 4 | Markdown `.md` | PDF（A4 閱讀版） | `pdf` |
| 5 | Markdown `.md` | Word `.docx` | `docx` |
| 6 | Markdown `.md` | Excel `.xlsx` | `xlsx` |

不做 PDF、DOCX、XLSX 之間直接互轉（例如 PDF → Word）。用戶要求時，說明不支援，並提出可以先轉成 Markdown；兩步轉換不等於無損還原，要由用戶自己決定。

不支援：`.doc`、`.xls`、`.xlsm`、`.txt`、圖片。請用戶在 Office「另存新檔」為 `.docx`／`.xlsx`，或把 `.txt` 改名為 `.md`。

## 對話流程

1. **收檔**：找到用戶上載的檔案。
   - Claude.ai／Project：通常在 `/mnt/user-data/uploads/`；找不到就 `ls /mnt/user-data` 或在工作目錄搜尋檔名。
   - Claude Code：用用戶給的路徑；沒有路徑就用 Glob 找。
   - 一次處理一個檔案；多個檔案就逐個處理，每個各自回報。
2. **輸入檢查**（腳本亦會再檢查一次）：
   - 副檔名在上表內；PDF／DOCX／XLSX 上限 50 MB，Markdown 上限 5 MB；檔案不是 0 bytes。
3. **確認目標格式**：
   - 來源是 PDF／DOCX／XLSX：目標只可能是 Markdown，不用問。
   - 來源是 Markdown：用戶未講明要 PDF、Word 還是 Excel，就問一次（列出三個選項），不要自行猜測。
   - 用戶要的路徑不在上表：說明原因，不執行。
4. **執行腳本**（路徑相對於本 SKILL.md 所在資料夾）：

   ```bash
   # Claude.ai／Project（技能資料夾已複製到沙盒；按實際位置調整路徑）
   python3 scripts/convert.py "/mnt/user-data/uploads/報告.pdf" --out /mnt/user-data/outputs
   python3 scripts/convert.py "/mnt/user-data/uploads/計劃.md" --to xlsx --out /mnt/user-data/outputs

   # Claude Code
   python3 ${CLAUDE_SKILL_DIR}/scripts/convert.py "報告.pdf" --out ./converted
   ```

   - 檔名有空格或中文時，路徑一定要加引號。
   - `--engine auto`（預設）：在 documd-converter repo 內會用 repo 的核心引擎（MarkItDown + Pandoc）；其他環境用隨附精簡引擎。不用手動選。
   - 缺套件時腳本會顯示 `pip install …`。可以安裝就安裝後重跑；沙盒沒有網絡就照實告訴用戶缺哪個套件，不要改用其他方法轉換。
5. **讀結果**：腳本最後一行是 JSON。按結束碼處理：

   | 結束碼 | 意思 | 你要做 |
   |---|---|---|
   | 0 | 成功 | 交付 `output` 檔案，附摘要 |
   | 3 | 掃描 PDF，沒有文字層 | 告訴用戶「未偵測到可抽取文字，可能需要 OCR」。沒有產生檔案，不要說成功，不要自己 OCR 或憑圖片打字 |
   | 4 | Markdown 沒有表格 | 告訴用戶 MD → XLSX 只匯出 Markdown 表格，沒有產生 Excel；可建議改轉 PDF／Word |
   | 2 | 輸入或路徑錯誤 | 轉述 `message`，教用戶怎樣修正 |
   | 1 | 其他錯誤 | 轉述 `message`；不要另外生成替代檔案 |

6. **交付**：
   - Claude.ai：輸出放在 `/mnt/user-data/outputs/`，在回覆中提供下載連結。
   - Markdown 結果：同時在回覆內用程式碼區塊顯示內容（太長就顯示前 60 行並說明已截短），方便直接複製。
   - 不覆寫任何現有檔案（腳本遇同名會自動加 `(1)`）。
7. **摘要**：最多 5 行，格式如下（直接用 JSON 內的 `summary` 為基礎）：

   ```
   已轉換：報告.pdf → 報告.md
   3 頁
   提示：第 3 頁（共 3 頁）未偵測到可抽取文字，可能需要 OCR；這些頁的內容沒有包括在輸出內。
   提醒：雙向轉檔不等於無損還原。
   ```

   有 `warnings` 就逐條（最多 2 條）放入摘要；其餘說「另有 N 項提示」並在摘要下方列出。

## 轉換規則及例外處理

### 1. PDF → MD
- 只抽取 PDF 文字層，保留閱讀次序。V1 不做 OCR。
- 全份沒有文字：結束碼 3，不產生檔案。
- 部分頁沒有文字：照常輸出，提示哪幾頁可能需要 OCR。
- 有 `(cid:數字)`：提示該部分字元無法解碼。
- 有密碼：提示先移除密碼。

### 2. DOCX → MD
- 保留標題（`#`）、清單（`-`／`1.`）、段落、表格（第一行作表頭）。
- 合併儲存格只輸出一次，其餘留空，不重覆數值。
- 圖片、頁首／頁尾、註解不轉換；有圖片時提示。

### 3. XLSX → MD
- 每個工作表一段 `## 工作表名稱`，按原有次序；隱藏工作表亦輸出並提示。
- 用 Excel 最後存檔時的計算結果，**不重算公式**；公式沒有已存結果就留空並提示，不自行計算。
- 空白保持空白；不出現 `NaN`、`None`、`12.0`、`00:00:00`。日期輸出 `YYYY-MM-DD`。
- 空白工作表只保留標題並提示。

### 4. MD → PDF
- A4、內嵌 Noto Sans HK（含 嘅、咗、啲、㗎 等港字），中文字不會變方格。
- 長表格自動分頁並重覆表頭；欄寬按內容縮放，不超出版面，長內容自動換行。
- 字型沒有的字元（例如 emoji）會在提示列出。圖片不載入，只顯示「[圖片：說明]」。

### 5. MD → DOCX
- 標題用 Word「標題 1–6」樣式；段落、項目／編號清單、表格（有框線，表頭粗體）全部可編輯。
- 連結只保留文字；圖片變成「[圖片：說明]」。

### 6. MD → XLSX
- 只匯出 Markdown 表格（`| 欄 | 欄 |` 加分隔行），一表一工作表。
- 工作表名稱：表格上方最近的標題；沒有標題就用 `Table_01`、`Table_02`…
- 自動修正：不合法字元 `[ ] : * ? / \` 改為 `_`；超過 31 字元截短；重覆名稱加 ` (2)`；修正時提示。
- **儲存格一律寫成文字**：`00123` 保持 `00123`；`=1+1`、`=SUM(A1:A3)`、`+852 …` 只是文字，不會執行公式。
- 沒有表格：結束碼 4，不產生檔案。

## 不可以做

- 不補造缺失值、不估算、不重算公式、不「修正」原文錯字。
- 不把轉檔結果說成與原檔完全一樣；一律提醒「雙向轉檔不等於無損還原」。
- 不上傳檔案到外部服務；轉檔只在本機／沙盒內執行。
- 不覆寫用戶原檔或現有輸出檔。

## 參考

- `reference.md`：繁中字型、各路徑格式限制、兩個引擎的差異、常見錯誤訊息。遇到字型、版面或輸出差異的問題時才讀。
