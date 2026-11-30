// 瀏覽器端到端測試（開發用）：選檔 → 選格式 → 轉檔 → 下載，六條路徑及錯誤情況。
// 執行：node tests/e2e_browser.cjs [輸出資料夾（截圖及下載檔）]
// 環境變數 KARY_URL：測試已在運行的伺服器（例如斷網測試）；未設定則自行啟動。
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const fs = require("fs");
const path = require("path");
const assert = require("assert/strict");

const ROOT = path.resolve(__dirname, "..");
const FIX = path.join(__dirname, "fixtures");
const PY = process.env.PYTHON || path.join(ROOT, ".venv", process.platform === "win32" ? "Scripts/python.exe" : "bin/python");
const OUT = process.argv[2];

function startServer() {
  if (process.env.KARY_URL) return Promise.resolve({ proc: null, url: process.env.KARY_URL.replace(/\/?$/, "/") });
  return new Promise((resolve, reject) => {
    const port = String(18000 + Math.floor(Math.random() * 2000));
    const proc = spawn(PY, ["app.py", "--port", port, "--no-browser"], { cwd: ROOT });
    let out = "";
    proc.stdout.on("data", (d) => {
      out += d;
      const m = out.match(/http:\/\/localhost:(\d+)/);
      if (m) resolve({ proc, url: `${m[0]}/` });
    });
    proc.stderr.on("data", (d) => process.stderr.write(d));
    proc.on("exit", (code) => reject(new Error(`server exited ${code}\n${out}`)));
  });
}

async function dropFile(page, name, type) {
  const b64 = fs.readFileSync(path.join(FIX, name)).toString("base64");
  const dt = await page.evaluateHandle(({ b64, name, type }) => {
    const bin = atob(b64);
    const dt = new DataTransfer();
    dt.items.add(new File([Uint8Array.from(bin, (c) => c.charCodeAt(0))], name, { type }));
    return dt;
  }, { b64, name, type });
  await page.dispatchEvent("#drop", "dragenter", { dataTransfer: dt });
  assert.ok(await page.$eval("#drop", (el) => el.classList.contains("over")), "拖入時應高亮");
  await page.dispatchEvent("#drop", "drop", { dataTransfer: dt });
}

const pick = (page, name) => page.setInputFiles("#file", path.join(FIX, name));
const enabledTargets = (page) => page.$$eval('input[name="target"]', (els) => els.filter((e) => !e.disabled).map((e) => e.value));
const checkedTarget = (page) => page.$eval('#formats', (b) => (b.querySelector("input:checked") || {}).value || null);
const visible = (page, sel) => page.$eval(sel, (el) => el.classList.contains("show"));
async function convertAndWait(page) {
  await page.click("#convert");
  await page.waitForFunction(() => /\b(ok|err|notext)\b/.test(document.getElementById("status").className));
  return page.getAttribute("#status", "class");
}
async function download(page, button) {
  const [dl] = await Promise.all([page.waitForEvent("download"), page.click(button)]);
  const buf = fs.readFileSync(await dl.path());
  if (OUT) fs.writeFileSync(path.join(OUT, dl.suggestedFilename()), buf);
  return { name: dl.suggestedFilename(), buf };
}

(async () => {
  const { proc, url } = await startServer();
  // Linux 上 Chromium 依 locale 判斷檔名編碼；POSIX locale 會把中文檔名改成 "download"（Windows / macOS 無此問題）
  const browser = await chromium.launch({ env: { ...process.env, LANG: "C.UTF-8", LC_ALL: "C.UTF-8" } });
  const context = await browser.newContext({ acceptDownloads: true, deviceScaleFactor: OUT ? 2 : 1, viewport: { width: 1180, height: 1000 } });
  await context.grantPermissions(["clipboard-read", "clipboard-write"], { origin: url.replace(/\/$/, "") });
  const page = await context.newPage();
  const foreign = [], failed = [];
  page.on("request", (req) => { const u = req.url(); if (!u.startsWith(url) && !u.startsWith("blob:") && !u.startsWith("data:")) foreign.push(u); });
  page.on("requestfailed", (req) => failed.push(req.url()));
  const results = [];
  const step = async (name, fn) => { await fn(); results.push(`✓ ${name}`); };
  const shot = async (name) => { if (OUT) await page.screenshot({ path: path.join(OUT, name), fullPage: true }); };

  try {
    await step("頁面載入：未選檔時不可轉檔；顯示「雙向轉檔不等於無損還原」", async () => {
      const res = await page.goto(url);
      assert.equal(res.status(), 200);
      await page.waitForFunction(() => document.querySelectorAll('input[name="target"]').length === 4);
      assert.deepEqual(await enabledTargets(page), []);
      assert.ok(await page.isDisabled("#convert"));
      assert.match(await page.textContent("main"), /雙向轉檔不等於無損還原/);
    });

    await step("XLSX → MD：拖放、只可選 Markdown、預覽按工作表分段", async () => {
      await dropFile(page, "銷售明細_多工作表.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      assert.deepEqual(await enabledTargets(page), ["md"]);
      assert.equal(await checkedTarget(page), "md");
      assert.match(await convertAndWait(page), /\bok\b/);
      const md = await page.inputValue("#preview");
      assert.ok(md.startsWith("## 銷售明細\n\n| 日期 | 門市 |") && md.includes("## 門店清單") && md.includes("## 空白表"));
      assert.ok(!/NaN|Unnamed|00:00:00/.test(md));
      assert.ok(!(await visible(page, "#fileResult")));
    });
    await shot("ui_xlsx_to_md.png");

    await step("MD 結果：複製 = 預覽；下載 UTF-8（無 BOM）= 預覽", async () => {
      await page.click("#copy");
      assert.equal(await page.evaluate(() => navigator.clipboard.readText()), await page.inputValue("#preview"));
      const { name, buf } = await download(page, "#downloadMd");
      assert.equal(name, "銷售明細_多工作表.md");
      assert.notDeepEqual([...buf.subarray(0, 3)], [0xef, 0xbb, 0xbf]);
      assert.equal(buf.toString("utf8"), await page.inputValue("#preview"));
    });

    await step("掃描 PDF → MD：顯示「可能需要 OCR」，沒有預覽、沒有下載", async () => {
      await pick(page, "掃描文件.pdf");
      assert.match(await convertAndWait(page), /\bnotext\b/);
      assert.match(await page.textContent("#statusTitle"), /未偵測到可抽取文字，可能需要 OCR/);
      assert.ok(!(await visible(page, "#mdResult")) && !(await visible(page, "#fileResult")));
    });
    await shot("ui_scanned_pdf.png");

    await step("繁中 PDF → MD", async () => {
      await pick(page, "繁中報告.pdf");
      assert.deepEqual(await enabledTargets(page), ["md"]);
      assert.match(await convertAndWait(page), /\bok\b/);
      assert.ok((await page.inputValue("#preview")).includes("屈臣氏門市推廣報告"));
    });

    await step("DOCX → MD（表格）", async () => {
      await pick(page, "門市推廣表.docx");
      assert.match(await convertAndWait(page), /\bok\b/);
      assert.ok((await page.inputValue("#preview")).includes("| 沙田新城市廣場 | 陳小姐 | 2026-12-01 | 18,000 | 週年慶 |"));
    });

    await step("MD 檔：只可選 PDF／Word／Excel，不預設格式", async () => {
      await pick(page, "兩個表格.md");
      assert.deepEqual(await enabledTargets(page), ["pdf", "docx", "xlsx"]);
      assert.equal(await checkedTarget(page), null);
      assert.ok(await page.isDisabled("#convert"));
    });

    await step("MD → XLSX：下載 .xlsx，2 個工作表", async () => {
      await page.check('input[value="xlsx"]');
      assert.match(await convertAndWait(page), /\bok\b/);
      assert.match(await page.textContent("#statusDetail"), /2 個工作表：門市目標、推廣員更表/);
      assert.ok(!(await visible(page, "#mdResult")));
      const { name, buf } = await download(page, "#downloadFile");
      assert.equal(name, "兩個表格.xlsx");
      assert.equal(buf.subarray(0, 2).toString(), "PK");
    });
    await shot("ui_md_to_xlsx.png");

    await step("MD → PDF：下載 A4 PDF", async () => {
      await page.check('input[value="pdf"]');
      assert.match(await convertAndWait(page), /\bok\b/);
      const { name, buf } = await download(page, "#downloadFile");
      assert.equal(name, "兩個表格.pdf");
      assert.equal(buf.subarray(0, 5).toString(), "%PDF-");
    });

    await step("MD → DOCX：下載 Word 檔", async () => {
      await page.check('input[value="docx"]');
      assert.match(await convertAndWait(page), /\bok\b/);
      const { name, buf } = await download(page, "#downloadFile");
      assert.equal(name, "兩個表格.docx");
      assert.equal(buf.subarray(0, 2).toString(), "PK");
    });

    await step("沒有表格的 MD → XLSX：顯示原因，不產生檔案", async () => {
      await pick(page, "沒有表格.md");
      await page.check('input[value="xlsx"]');
      assert.match(await convertAndWait(page), /\berr\b/);
      assert.match(await page.textContent("#statusDetail"), /沒有表格，未產生 Excel 檔/);
      assert.ok(!(await visible(page, "#fileResult")) && !(await visible(page, "#mdResult")));
    });
    await shot("ui_md_no_table.png");

    await step("超出大小限制的 MD：選檔時已拒絕", async () => {
      await page.setInputFiles("#file", { name: "大檔.md", mimeType: "text/markdown", buffer: Buffer.alloc(6 * 1024 * 1024, 0x61) });
      assert.match(await page.textContent("#statusDetail"), /超過 Markdown\s+5 MB 上限/);
      assert.ok(await page.isDisabled("#convert"));
    });

    await step("不支援的檔案（.xls）被拒", async () => {
      await page.setInputFiles("#file", { name: "舊報表.xls", mimeType: "application/vnd.ms-excel", buffer: Buffer.from("x") });
      assert.match(await page.textContent("#statusDetail"), /另存新檔/);
      assert.ok(await page.isDisabled("#convert"));
    });

    await step("頁面沒有任何對外請求、沒有載入失敗的資源", async () => {
      assert.deepEqual(foreign, []);
      assert.deepEqual(failed.filter((u) => !u.startsWith("blob:")), []);
    });
    console.log(results.join("\n"));
    console.log(`\nE2E 全部通過（${results.length} 項）`);
  } catch (err) {
    console.log(results.join("\n"));
    console.error("✗ 失敗：", err);
    process.exitCode = 1;
  } finally {
    await browser.close();
    if (proc) proc.kill();
  }
})();
