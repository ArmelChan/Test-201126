# DocuMD 文件雙向轉檔 v2（前稱 KARY Markdown 轉檔工具）

在自己電腦的瀏覽器內轉檔：**選檔 → 選輸出格式 → 轉檔 → 下載**。
Markdown 亦可不用 .md 檔：步驟 1 按「貼上 Markdown」，把文字貼上後直接轉成 PDF、Word 或 Excel（輸出檔名預設取第一個標題，可自訂）。

| 來源 | 輸出 | 引擎（全部在本機執行） |
|---|---|---|
| PDF | Markdown | Microsoft MarkItDown |
| Word（.docx） | Markdown | Microsoft MarkItDown |
| Excel（.xlsx） | Markdown | Microsoft MarkItDown |
| Markdown（.md） | PDF（A4 閱讀版） | Pandoc 解析 ＋ reportlab 排版，內嵌 Noto Sans HK 字型 |
| Markdown（.md） | Word（.docx） | Pandoc |
| Markdown（.md） | Excel（.xlsx） | Pandoc 解析 ＋ openpyxl |

只支援以上六條路徑；**不做 PDF、DOCX、XLSX 之間直接互轉**。
**雙向轉檔不等於無損還原**：例如 PDF → MD → PDF 不會還原原本的版面、字型、圖片或公式。

- 日常轉檔不需要網絡、VPN、雲端帳號、AI API 或 credits。
- 首次安裝依賴需要上網（約 450 MB）；安裝完成後，網頁、字型及轉檔引擎全部由本機載入，不用 CDN。
- 預設只供本機使用（127.0.0.1），不會開啟 LAN 分享、不改防火牆、不改 hosts／DNS。

---

## 啟動及停止

### Linux（已驗證：Python 3.13，本專案開發環境）

```bash
./start.sh
```

瀏覽器開啟 <http://localhost:8765>。停止：在該終端機按 `Ctrl+C`，或在另一個終端機執行：

```bash
./stop.sh
```

### Windows 10／11（未驗證：未在 Windows 實機執行過；所需套件已確認有 Windows 安裝檔）
1. 到 <https://www.python.org/downloads/windows/> 安裝 **Python 3.13**，安裝第一頁剔選 **「Add python.exe to PATH」**。
2. 雙擊 **`Start-Windows.bat`**。首次會下載依賴（1–5 分鐘）。
3. 瀏覽器開啟 <http://localhost:8765>。
4. 停止：關閉黑色視窗，或按 `Ctrl+C`，或雙擊 `Stop-Windows.bat`。

### macOS（Apple Silicon，未驗證：未在 Mac 實機執行過；所需套件已確認有 Mac 安裝檔）
1. 到 <https://www.python.org/downloads/macos/> 安裝 **Python 3.13**。
2. 首次：在 `Start-Mac.command` 按右鍵 →「開啟」（亦可在終端機執行 `./start.sh`）。
3. 停止：在終端機視窗按 `Ctrl+C`，或執行 `./stop.sh`。

> Intel Mac 不支援：MarkItDown 需要的 onnxruntime 沒有 Intel Mac 安裝檔。

### 連接埠
- 固定使用 **8765**，網址 <http://localhost:8765>。
- 如 8765 已被其他程式佔用，工具**不會自動改用其他網址**，而是顯示訊息並停止。改用其他連接埠：

```bash
./start.sh --port 8766
```

  Windows：`Start-Windows.bat --port 8766`，然後開 <http://localhost:8766>（停止時：`./stop.sh 8766` 或 `Stop-Windows.bat 8766`）。
- 如工具本身已在運行，再次啟動只會提示「已在運行」並打開同一網址。

---

## 手機及電腦介面（響應式）

- **電腦（闊度 ≥ 1024 px）**：步驟 1「選擇檔案」與步驟 2「選擇輸出格式」並排；可把檔案拖放到頁面任何位置。
- **手機（375–430 px）**：單欄排列；大按鈕「按此選擇檔案」開啟手機的檔案選擇器；「轉檔」按鈕固定在畫面底部，單手可完成選檔 → 選格式 → 轉檔 → 預覽／下載。
- **裝置預覽切換**（頁頂「裝置預覽」，開發及驗收用）：`自動`（跟隨瀏覽器闊度）、`電腦 1280`、`手機 390×844`（在電腦上以手機外框顯示同一頁面，可直接操作）。選擇會記住；亦可用網址 `http://localhost:8765/?device=mobile`。手機實機上不顯示此列。
- 手機要連到電腦上的轉檔工具，需要先按下面「可選：LAN 模式」設定；預設只限本機，手機無法連線。Windows 主機 3 步指引：[`docs/LAN_PHONE_TEST.md`](docs/LAN_PHONE_TEST.md)。

---

## 在 Claude.ai／Claude Code 使用（Skill）

同一套六條路徑規則亦包裝成 Claude Skill：`../.claude/skills/kary-md-converter/`（`SKILL.md`、`scripts/convert.py`、`reference.md`、繁中字型）。

- **Claude.ai／Claude Project**：上載 `dist/kary-md-converter.zip`（repo 已附最新版；修改 Skill 後用 `.venv/bin/python tools/build_skill_zip.py` 重新產生），步驟見 [`docs/CLAUDE_PROJECT_SETUP.md`](docs/CLAUDE_PROJECT_SETUP.md)。檔案會上載到 Claude.ai 處理，機密文件請用本機工具。
- **Claude Code**：在 repo 內開 Claude Code 會自動偵測；輸入 `/kary-md-converter` 或直接說明轉檔需求。
- **命令列**：`python3 ../.claude/skills/kary-md-converter/scripts/convert.py 報告.pdf`、`… 計劃.md --to xlsx`。在 repo 內會沿用本工具的核心引擎（MarkItDown + Pandoc）；Claude.ai 沙盒內用隨附精簡引擎（pdfplumber、python-docx、openpyxl、reportlab），規則相同，排版細節差異見 `reference.md`。

---

## 雲端版（Vercel，可選）

同一介面另有雲端版，手機及電腦毋須 VPN、毋須同一 Wi-Fi 即可使用。**預設沒有部署**，要由擁有人在 Vercel 匯入本 repo 才會上線。

| 項目 | 雲端版 | 本機版 |
|---|---|---|
| 檔案大小 | **4.5 MB 上限**（Vercel 函式上傳／回傳限制；輸出檔約 3.3 MB 以內） | 50 MB（Markdown 5 MB） |
| 檔案去向 | **會上傳到 Vercel（香港 hkg1）**，在記憶體內處理，不儲存、不記錄檔名 | 不離開電腦 |
| 引擎 | 純 Python 精簡引擎（`.claude/skills/kary-md-converter/scripts/kary_lite.py`），不需 Pandoc | MarkItDown ＋ Pandoc |
| 介面 | 同一響應式介面；頂部顯示「檔案大小上限 4.5 MB」及「檔案會經雲端處理，請勿上傳機密資料」 | — |

- 程式：repo 根目錄的 `kary_cloud/app.py`（Flask）、`pyproject.toml`、`vercel.json`、`.python-version`、`uv.lock`。
- 部署：Vercel → Add New → Project → 匯入 `ArmelChan/Test-201126` → Framework 自動偵測為 Flask，Root Directory 保持 `./`，不需環境變數 → Deploy。
- 如 Vercel 的 Root Directory 設為 `kary-md-converter`，Vercel 會改為直接載入本機版 `app.py`（完整引擎 MarkItDown ＋ Pandoc，函式較大、冷啟動較慢）。`app.py` 偵測到 `VERCEL` 環境變數時會自動：只接受 `VERCEL_URL`、`VERCEL_PROJECT_PRODUCTION_URL`、`VERCEL_BRANCH_URL` 及 `test-201126.vercel.app` 主機名稱、顯示雲端提示、上限改為 4.5 MB。本機執行時 Host 驗證不變。自訂網域需加入 `app.py` 的 `VERCEL_FIXED_HOSTS`。
- 條款：Vercel 免費 Hobby 方案只限個人或非商業用途；公司日常使用可能需要 Pro 方案。
- 本機試行雲端版：`kary-md-converter/.venv/bin/pip install flask`，然後在 repo 根目錄執行 `kary-md-converter/.venv/bin/python -m kary_cloud.dev`。

---

## 輸出規則

| 路徑 | 規則 |
|---|---|
| PDF → MD | 抽取 PDF 文字層。完全沒有文字（掃描檔）時顯示「未偵測到可抽取文字，可能需要 OCR」，不產生檔案、不顯示成功。部分頁是掃描影像時照常輸出，並列明哪幾頁沒有文字。V1 不做 OCR。 |
| DOCX → MD | 保留標題、清單、段落及表格；合併儲存格不重覆數值。 |
| XLSX → MD | 每個工作表一段 `## 工作表名稱`，按原有次序。不重算公式（用 Excel 存檔時的結果）；空白保持空白，不出現 `NaN`、`Unnamed: 1`、`12.0`。 |
| MD → PDF | A4、內嵌 Noto Sans HK（含 嘅、咗、啲、㗎 等港字）。長表格自動分頁並重覆表頭，欄寬不超出版面。字型沒有的字元（例如 emoji）會在提示中列出。網上／本機圖片不載入，只顯示說明文字。 |
| MD → DOCX | 可編輯的標題（Heading 樣式）、段落、清單（Word 編號）及表格（有框線）。 |
| MD → XLSX | 只匯出 Markdown 表格，一表一工作表。工作表名稱用表格上方最近的標題；沒有標題則用 `Table_01`、`Table_02`…。不合法字元（`[ ] : * ? / \`）、超過 31 字元、重覆名稱會自動修正並提示。儲存格一律寫成文字：`00123` 保持 `00123`，`=1+1` 只是文字，不會計算。沒有表格就提示，不產生檔案。 |

Markdown 結果另外提供純文字預覽及「複製」；預覽是純文字框，不會執行 HTML 或 JavaScript。

### 常見錯誤訊息

| 訊息 | 原因／處理 |
|---|---|
| 未偵測到可抽取文字，可能需要 OCR | 掃描 PDF。需另外做 OCR。 |
| Markdown 內沒有表格，未產生 Excel 檔 | MD → XLSX 只匯出 `| 欄 | 欄 |` 格式的表格。 |
| 檔案超過 50 MB／Markdown 超過 5 MB 上限 | 分拆檔案後再轉。 |
| Markdown 檔不是 UTF-8 編碼 | 用記事本或 VS Code 另存為 UTF-8。 |
| 缺少 PDF 繁中字型檔／缺少 Pandoc／缺少 Python 套件 | 工具資料夾不完整或依賴未裝好。重新取得完整資料夾，或刪除 `.venv` 後再執行啟動檔。介面會停用受影響的格式並顯示原因。 |
| 連接埠已被其他程式佔用 | 見上面「連接埠」。 |
| 舊版 .doc／.xls、設有密碼的檔案 | 先在 Office 另存為 .docx／.xlsx 或移除密碼。 |

---

## 私隱及安全
- 檔案只由瀏覽器傳到同一部電腦上的本機服務，不傳往外部；不寫入原檔，不覆寫任何檔案（下載由瀏覽器另存）。
- 轉換在記憶體內完成；Pandoc 的暫存目錄每次轉換後即刪除。
- 日誌只記錄轉換類型、大小、用時及結果代碼，**不記錄檔名或內容**。
- Pandoc 以 `--sandbox` 執行：不讀取其他本機檔案，不下載網上圖片。
- 網頁的 Content-Security-Policy 只容許連回本機服務；沒有分析追蹤、沒有用戶帳號、沒有公開部署。

---

## 可選：LAN 模式（預設關閉，工具不會替你設定）

讓同一網絡的其他裝置使用本機的轉檔工具。**注意：**同一網絡內可連到此電腦的人都可以用這個工具；檔案經網絡以未加密 HTTP 傳送。只在信任的家居／辦公室網絡使用。

1. **找出主機內網 IP**：Windows 執行 `ipconfig`（看「IPv4 位址」）；macOS 執行 `ipconfig getifaddr en0`；Linux 執行 `hostname -I`。以下假設是 `192.168.1.20`。
2. **以 IP 啟動並驗證**：

```bash
./start.sh --host 0.0.0.0 --allow-host 192.168.1.20
```

   （Windows：`Start-Windows.bat --host 0.0.0.0 --allow-host 192.168.1.20`）
   先在主機本身開 <http://192.168.1.20:8765>，再用另一部裝置開同一網址。工具只接受 `--allow-host` 列明的名稱，其他名稱一律拒絕。
3. **如另一部裝置連不到**：
   - 主機防火牆可能封鎖 8765。是否開放、只開放給「私人網絡」，請自行或由 IT 決定；本工具不會改防火牆。
   - **同一 Wi-Fi 不代表裝置一定可互通**：訪客網絡、路由器的「AP／用戶端隔離」、公司網絡分段（VLAN）都會阻擋裝置之間的連線。
4. **（可選）本地 DNS 名稱**：確認 IP 可用後，才按需要在路由器或內部 DNS 加一條紀錄，例如 `converter.home.arpa → 192.168.1.20`（`home.arpa` 是家居網絡專用網域）。建議先在路由器為主機設定固定 IP。然後啟動時加上該名稱：

```bash
./start.sh --host 0.0.0.0 --allow-host 192.168.1.20 --allow-host converter.home.arpa
```

   以上 DNS 設定需在路由器／DNS 伺服器自行完成，本工具及本 repo 沒有設定任何 DNS。
5. 不用時，以平常方式（不加 `--host`）啟動，即回復只限本機。

---

## 已知限制
- 不做 OCR；掃描 PDF 需要另外處理。
- PDF → MD 的文字次序跟從 PDF 內部排序；中文段落換行位置可能多出空行。
- XLSX → MD 不保留儲存格格式：`15.3%` 輸出 `0.153`。
- MD → PDF 不載入圖片；emoji 等字型沒有的字元會顯示為方格（會有提示列出）。
- MD → XLSX 只處理 Markdown 管線表格（`| 欄 | 欄 |`），HTML `<table>` 不計。
- 單檔上限：PDF／DOCX／XLSX 50 MB，Markdown 5 MB。

---

## 開發及驗收（KARY 日常使用不需要）

```bash
.venv/bin/pip install -r requirements-dev.txt
```

```bash
.venv/bin/python -m pytest -q
```

```bash
node tests/e2e_browser.cjs            # 預設跑電腦 1280×800 及手機 390×844 兩次
```

```bash
sudo bash tests/offline_check.sh
```

- `tests/test_acceptance.py`：PDF／DOCX／XLSX → MD（繁中 PDF、表格 DOCX、多工作表 XLSX、掃描 PDF 等）。
- `tests/test_md_export.py`：MD → PDF／DOCX／XLSX、工作表命名、`00123`／`=1+1`、缺字型、缺 Pandoc、大小限制、不讀外部資源、不留暫存檔。
- `tests/test_server.py`：只聽 127.0.0.1、只允許六條路徑、連接埠被佔用的提示、日誌不含檔名、可選 LAN 模式。
- `tests/e2e_browser.cjs`：瀏覽器內走完六條路徑（需要 Node.js ＋ Playwright）；電腦 1280×800 及手機 390×844（觸控）各跑一次，每個畫面檢查沒有水平捲動破版，並測試裝置預覽切換。`KARY_VIEWPORTS=390x844` 只跑指定視窗。
- `tests/test_cloud.py`：雲端版 API（六條路徑、4.5 MB 上限、雲端提示、跨站請求）。`KARY_SERVER=cloud node tests/e2e_browser.cjs` 以雲端版跑同一套 e2e；`KARY_SERVER=vercel` 則模擬 Vercel Root Directory 為 `kary-md-converter` 的情況（`app.py` 加 `VERCEL=1`，完整引擎）。
- e2e 亦涵蓋：「貼上 Markdown」→ PDF／Word／Excel、大寫 `.MD`、`.txt` 提示、無表格黃色提示、品牌名稱，以及選檔器 `accept` 含 `text/markdown`、`text/plain`。
- `tests/test_skill.py`：Skill 的 `SKILL.md`（≤ 500 行、frontmatter 欄位符合 Agent Skills 規格）、zip 結構，以及 `scripts/convert.py` 用 repo 引擎及精簡引擎各跑六條路徑。
- `tests/offline_check.sh`：在只有 loopback 的網絡命名空間（Linux）內啟動工具及瀏覽器，再跑 E2E。
- 測試檔：`tests/fixtures/`（全部為非機密的自製內容），可直接拖入工具試用。

### 授權
- `fonts/NotoSansHK-*.ttf`：Noto Sans HK，SIL Open Font License 1.1（見 `fonts/OFL.txt`），由 `tools/make_fonts.py` 從 Google Fonts 可變字型轉成靜態字型。
- Pandoc 由 `pypandoc_binary` 套件提供（GPL-2.0-or-later），以獨立程式方式呼叫。
- 依賴版本全部鎖定於 `requirements.txt`；`lxml` 必須維持 6.1.3（6.2.0 會令 MarkItDown 0.1.9 的 DOCX 轉換失敗）。
