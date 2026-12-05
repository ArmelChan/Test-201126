# KARY 轉檔 Skill：匯入 Claude.ai 及建立轉檔 Project

> 用途：在 Claude.ai 對話或 Project 內上載檔案，請 Claude 轉檔，Claude 會用同一套規則同腳本處理（六條路徑）。

## 1. 開啟必要功能（只做一次）
- **個人帳戶（Pro／Max）**：Settings → Capabilities → 開啟「Code execution and file creation」（新版介面叫「Create and edit files」）。
- **Team／Enterprise**：需管理員在 Organization settings → Plugins & skills → Policy，開啟「Code execution and file creation」及「Skills」。

## 2. 上載 Skill
1. 取得 `kary-md-converter.zip`（解壓後第一層是 `kary-md-converter/` 資料夾，內有 `SKILL.md`）。**不要解壓後再重新壓縮**。
2. Claude.ai 左下角 → **Customize → Skills** → 按「＋」→「Create skill」→「Upload a skill」→ 選擇 zip。
3. 上載後確認 `kary-md-converter` 的開關已**開啟**。
4. 如顯示「ZIP file exceeds size limits」：通知負責同事處理（字型檔約 7 MB，是套件主要大小）。

## 3. 建立專屬轉檔 Project（建議）
1. 左邊 **Projects → New project**，名稱：`KARY 轉檔`。
2. Project instructions 貼上：
   ```
   轉檔一律使用 kary-md-converter skill 及其 scripts/convert.py，只做六條路徑。
   來源是 Markdown 而我未講明格式時，先問我要 PDF、Word 還是 Excel。
   完成後提供下載檔，再用最多 5 行繁體中文摘要；有提示要列出。
   不要補數、不要重算公式、不要自行 OCR。
   ```
3. Skill 在帳戶層面開啟，Project 內及一般對話都可使用；不需要再上載到 Project knowledge。

## 4. 日常用法
| 你的要求 | 結果 |
|---|---|
| 上載 PDF／Word／Excel + 「轉做 Markdown」 | 下載 `.md`，對話內顯示內容 |
| 上載 `.md` + 「轉 PDF」／「轉 Word」／「轉 Excel」 | 下載對應檔案 |
| 上載掃描 PDF | 提示「可能需要 OCR」，**不會**生成檔案 |
| `.md` 沒有表格 + 「轉 Excel」 | 提示沒有表格，**不會**生成檔案 |

- Excel 輸出全部是文字格式：`00123` 保持 `00123`，`=1+1` 不會計算。
- **雙向轉檔不等於無損還原**：PDF → MD → PDF 不會還原原本版面、圖片。
- 檔案會上載到 Claude.ai 處理；機密文件請改用電腦上的本機轉檔工具（`http://localhost:8765`）。

## 5. Claude Code（技術同事用）
repo 內已有 `.claude/skills/kary-md-converter/`，在 repo 開啟 Claude Code 會自動偵測；輸入 `/kary-md-converter` 或直接說明轉檔需求即可。
