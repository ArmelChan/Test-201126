# KARY Markdown 轉檔工具 V1

把 PDF、Word（.docx）、Excel（.xlsx）轉成 Markdown 純文字：拖放 → 預覽 → 複製或下載 UTF-8 `.md`。

- 轉檔引擎：Microsoft MarkItDown 0.1.9（本機執行）
- 全程在本機處理：不上傳檔案、不需登入、不使用外部 API、不寫暫存檔

---

## 安裝（只需做一次）

### Windows 10 / 11
1. 到 <https://www.python.org/downloads/windows/> 下載 **Python 3.13**（Windows installer 64-bit）。安裝第一頁剔選 **「Add python.exe to PATH」**。
2. 把整個 `kary-md-converter` 資料夾放到電腦，例如 `文件\kary-md-converter`。
3. 雙擊 **`Start-Windows.bat`**。
   首次會下載套件（約 300 MB，1–5 分鐘，需要上網一次）；完成後瀏覽器會自動開啟工具頁。

### Mac（Apple Silicon：M1–M4）
1. 到 <https://www.python.org/downloads/macos/> 安裝 **Python 3.13**。
2. 首次開啟：在 `Start-Mac.command` 上按右鍵 →「開啟」（macOS 對下載的程式有安全提示）。
   亦可在「終端機」執行：

```bash
bash Start-Mac.command
```

> 支援 Python 3.12 / 3.13 / 3.14。Intel Mac 暫不支援（MarkItDown 依賴的 onnxruntime 沒有 Intel Mac 安裝檔）。

---

## 使用
1. 雙擊啟動檔，會開啟一個黑色視窗及瀏覽器頁面 `http://127.0.0.1:8765`（如連接埠被佔用，會自動改用下一個，以黑色視窗顯示的網址為準）。
2. 把檔案拖放到虛線框（或按「按此選擇檔案」）。
3. 檢查預覽 → 按 **複製 Markdown** 或 **下載 .md**。
4. 用完關閉黑色視窗即停止。之後每次使用都是離線運作。

---

## 輸出規則

| 類型 | 輸出 |
|---|---|
| PDF | 抽取 PDF 文字層原文。**完全沒有文字層**（掃描檔）時只顯示「未偵測到可抽取文字，可能需要 OCR」，不顯示成功、不產生檔案、下載按鈕停用。部分頁是掃描影像時，照常輸出並列明哪幾頁沒有文字。 |
| DOCX | 標題轉 `#`、表格轉 Markdown 表格；合併儲存格只出現一次，不重覆數值。 |
| XLSX | 每個工作表一段 `## 工作表名稱`，按原有次序；第一行作表頭。空白儲存格保持空白（不出現 `NaN`、`Unnamed: 1`、`數量.1`）；整數不會變成 `12.0`；日期輸出 `2026-11-02`；儲存格內文字如 `N/A`、`NULL` 照原樣保留；公式取 Excel 存檔時的計算結果。表格上方／左方的整行整欄空白不輸出，中間的空行照樣保留。 |

### 提示訊息（黃色框）

| 提示 | 意思 / 處理 |
|---|---|
| 第 N 頁未偵測到可抽取文字 | 該頁是掃描影像，內容不在輸出內；需要 OCR。 |
| 有 N 處字元無法解碼 (cid:數字) | PDF 字型缺少文字對照表；該部分需要 OCR 或請對方重新匯出 PDF。 |
| 已把 N 個「康熙部首」字元還原 | 部分 PDF 把「金」存成外觀相同的「⾦」，已還原，方便搜尋及 VLOOKUP。 |
| 公式儲存格沒有已計算數值 | 檔案由系統匯出、未經 Excel 存檔；輸出留空，不自行計算。用 Excel 開啟、儲存後再轉換。 |
| 工作表是隱藏的 | 隱藏工作表內容亦已輸出，請自行決定是否刪除。 |
| 工作表沒有資料 | 只保留工作表名稱。 |
| 文件包含圖片 / 頁首頁尾 | 圖片內文字、頁首頁尾內容不會轉換。 |

---

## 已知限制
- 掃描 PDF 需要 OCR，V1 不做 OCR。
- PDF 文字次序跟從 PDF 內部排序；中文段落的換行位置可能多出空行（pdfminer 版面分析的結果），文字本身不受影響。
- Word / Excel 內的 `*` 會輸出為 `\*`（Markdown 語法跳脫，避免在 Markdown 閱讀器變成斜體）；`_` 照原樣，例如 `WT_1001`。
- Excel 儲存格格式不保留，輸出原始數值：例如 `15.3%` 輸出為 `0.153`，`$1,580.50` 輸出為 `1580.5`。
- Word 表格如沒有設定「標題列」，Markdown 會多一行空白表頭（Markdown 表格語法要求）；Word 表格儲存格內的「|」會令該行欄位錯位。
- 不支援 `.doc`、`.xls`、`.xlsm`、設有開啟密碼的檔案（會顯示原因）。
- 單檔上限 50 MB；5 萬行 × 10 欄 Excel 約 20 秒。

## 私隱及安全
- 伺服器只監聽 `127.0.0.1`，其他電腦無法連入；亦會拒絕其他網站發出的請求（Host / Origin 檢查）。
- 檔案只在記憶體內轉換，不寫暫存檔。
- 頁面的 Content-Security-Policy 只容許連回本機。
- 已在完全斷網的環境驗證：載入及轉檔全部正常。

## 疑難排解
| 情況 | 處理 |
|---|---|
| 「Python 3.12 / 3.13 / 3.14 was not found」 | 按上面步驟安裝 Python，記得剔選「Add python.exe to PATH」。 |
| 首次安裝失敗 | 檢查網絡；公司網絡如需 proxy，請 IT 協助首次安裝。再雙擊啟動檔會自動重建。 |
| 想重新安裝 | 刪除資料夾內的 `.venv` 資料夾，再雙擊啟動檔。 |
| 頁面顯示「未能連接本機轉檔程式」 | 黑色視窗已關閉；重新雙擊啟動檔。 |

---

## 開發及驗收（KARY 日常使用不需要）

```bash
.venv/bin/pip install -r requirements-dev.txt
```

```bash
.venv/bin/python -m pytest
```

```bash
node tests/e2e_browser.cjs
```

- `tests/test_acceptance.py`：四類驗收檔、Excel 邊界情況、錯誤處理、轉檔期間不得有任何對外連線。
- `tests/test_server.py`：只聽 127.0.0.1、拒絕外來 Host / Origin、回傳格式。
- `tests/e2e_browser.cjs`：瀏覽器拖放 → 預覽 → 複製 → 下載（檢查 UTF-8、無 BOM、內容與預覽一致）；掃描 PDF 不可下載（需要 Node.js + Playwright）。
- `tests/fixtures/`：驗收檔，可直接拖入工具試用；由 `tests/make_fixtures.py` 產生（需要 LibreOffice）。

| 驗收檔 | 驗證重點 |
|---|---|
| `繁中報告.pdf` | Word 匯出的兩頁繁中 PDF |
| `門市推廣表.docx` | 表格、空白格、合併儲存格 |
| `銷售明細_多工作表.xlsx` | 3 個工作表（含空白格、空行、日期、公式、重覆欄名、空白工作表） |
| `掃描文件.pdf` | 純影像 PDF → OCR 提示、不可下載 |
| `混合_部分掃描.pdf` | 第 2 頁是影像 → 成功並提示頁碼 |
| `公式未重算.xlsx` | 公式沒有計算結果 → 留空並提示 |
| `加密_密碼1234.pdf` | 設有密碼 → 顯示原因 |

### 技術說明
- PDF、DOCX 直接使用 MarkItDown 內建轉換器。XLSX 沿用 MarkItDown 的 `XlsxConverter`（pandas + openpyxl 讀取、MarkItDown 的 HTML→Markdown 轉換），只改讀取參數及表格渲染一步，原因是原生輸出會補上 `NaN`、`Unnamed: 1`、`數量.1`、`12.0`、`00:00:00`。
- `requirements.txt` 鎖定全部版本。`lxml` 必須維持 6.1.3：lxml 6.2.0 會令 MarkItDown 0.1.9 所有 DOCX 轉換失敗。升級任何套件前先跑上面的測試。
