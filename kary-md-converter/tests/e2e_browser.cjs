// 瀏覽器端到端測試（開發用）：拖放 → 預覽 → 複製 → 下載 UTF-8 .md；掃描 PDF 不可下載。
// 執行：node tests/e2e_browser.cjs [截圖輸出資料夾]
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const fs = require("fs");
const path = require("path");
const assert = require("assert/strict");

const ROOT = path.resolve(__dirname, "..");
const FIX = path.join(__dirname, "fixtures");
const PY = process.env.PYTHON || path.join(ROOT, ".venv", process.platform === "win32" ? "Scripts/python.exe" : "bin/python");
const SHOTS = process.argv[2];

function startServer() {
  return new Promise((resolve, reject) => {
    const proc = spawn(PY, ["app.py", "--port", "0", "--no-browser"], { cwd: ROOT });
    let out = "";
    proc.stdout.on("data", (d) => {
      out += d;
      const m = out.match(/http:\/\/127\.0\.0\.1:(\d+)\//);
      if (m) resolve({ proc, url: m[0] });
    });
    proc.stderr.on("data", (d) => process.stderr.write(d));
    proc.on("exit", (code) => reject(new Error(`server exited ${code}\n${out}`)));
  });
}

async function dropFile(page, name, type) {
  const b64 = fs.readFileSync(path.join(FIX, name)).toString("base64");
  const dt = await page.evaluateHandle(({ b64, name, type }) => {
    const bin = atob(b64);
    const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
    const dt = new DataTransfer();
    dt.items.add(new File([bytes], name, { type }));
    return dt;
  }, { b64, name, type });
  await page.dispatchEvent("#drop", "dragenter", { dataTransfer: dt });
  assert.ok(await page.$eval("#drop", (el) => el.classList.contains("over")), "拖入時應高亮");
  await page.dispatchEvent("#drop", "drop", { dataTransfer: dt });
}

const waitDone = (page) =>
  page.waitForFunction(() => /\b(ok|err|notext)\b/.test(document.getElementById("status").className));

(async () => {
  const { proc, url } = await startServer();
  // Linux 上 Chromium 依 locale 判斷檔名編碼；POSIX locale 會把中文檔名改成 "download"（Windows / macOS 無此問題）
  const browser = await chromium.launch({ env: { ...process.env, LANG: "C.UTF-8", LC_ALL: "C.UTF-8" } });
  const context = await browser.newContext({ acceptDownloads: true, deviceScaleFactor: SHOTS ? 2 : 1,
                                              viewport: { width: 1180, height: 900 } });
  await context.grantPermissions(["clipboard-read", "clipboard-write"], { origin: url.replace(/\/$/, "") });
  const page = await context.newPage();
  const foreign = [];
  page.on("request", (req) => { if (!req.url().startsWith(url) && !req.url().startsWith("blob:")) foreign.push(req.url()); });
  const results = [];
  const step = async (name, fn) => { await fn(); results.push(`✓ ${name}`); };

  try {
    await page.goto(url);

    await step("XLSX 拖放 → 預覽（按工作表分段、無 NaN）", async () => {
      await dropFile(page, "銷售明細_多工作表.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      await waitDone(page);
      assert.match(await page.getAttribute("#status", "class"), /\bok\b/);
      const md = await page.inputValue("#preview");
      assert.ok(md.startsWith("## 銷售明細\n\n| 日期 | 門市 |"));
      assert.ok(md.includes("## 門店清單") && md.includes("## 空白表"));
      assert.ok(!/NaN|Unnamed|00:00:00/.test(md));
      assert.match(await page.textContent("#statusDetail"), /3 個工作表：銷售明細、門店清單、空白表/);
      assert.match(await page.textContent("#warnings"), /空白表.*沒有資料/);
    });
    if (SHOTS) await page.screenshot({ path: path.join(SHOTS, "ui_xlsx_ok.png"), fullPage: true });

    await step("複製 Markdown = 預覽內容", async () => {
      await page.click("#copy");
      const clip = await page.evaluate(() => navigator.clipboard.readText());
      assert.equal(clip, await page.inputValue("#preview"));
      assert.equal(await page.textContent("#toast"), "已複製");
    });

    await step("下載 .md：檔名正確、UTF-8、無 BOM、內容 = 預覽", async () => {
      const [dl] = await Promise.all([page.waitForEvent("download"), page.click("#download")]);
      assert.equal(dl.suggestedFilename(), "銷售明細_多工作表.md");
      const buf = fs.readFileSync(await dl.path());
      assert.notDeepEqual([...buf.subarray(0, 3)], [0xef, 0xbb, 0xbf]);
      assert.ok(Buffer.from(buf.toString("utf8"), "utf8").equals(buf), "必須是有效 UTF-8");
      assert.equal(buf.toString("utf8"), await page.inputValue("#preview"));
    });

    await step("掃描 PDF：顯示 OCR 提示、清空預覽、不可下載", async () => {
      await dropFile(page, "掃描文件.pdf", "application/pdf");
      await waitDone(page);
      assert.match(await page.getAttribute("#status", "class"), /\bnotext\b/);
      assert.equal((await page.textContent("#statusTitle")).trim(), "未偵測到可抽取文字，可能需要 OCR");
      assert.ok(!(await page.textContent("#status")).includes("已轉換"));
      assert.equal(await page.inputValue("#preview"), "");
      assert.ok(await page.isDisabled("#download"));
      assert.ok(await page.isDisabled("#copy"));
    });
    if (SHOTS) await page.screenshot({ path: path.join(SHOTS, "ui_scanned_pdf.png"), fullPage: true });

    await step("DOCX（選擇檔案）→ 表格", async () => {
      await page.setInputFiles("#file", path.join(FIX, "門市推廣表.docx"));
      await waitDone(page);
      const md = await page.inputValue("#preview");
      assert.ok(md.includes("| 沙田新城市廣場 | 陳小姐 | 2026-12-01 | 18,000 | 週年慶 |"));
      assert.ok(!(await page.isDisabled("#download")));
    });

    await step("繁中 PDF → 2 頁文字", async () => {
      await page.setInputFiles("#file", path.join(FIX, "繁中報告.pdf"));
      await waitDone(page);
      assert.match(await page.textContent("#statusDetail"), /2 頁/);
      assert.ok((await page.inputValue("#preview")).includes("屈臣氏門市推廣報告"));
    });

    await step("部分掃描 PDF → 成功但提示第 2 頁", async () => {
      await page.setInputFiles("#file", path.join(FIX, "混合_部分掃描.pdf"));
      await waitDone(page);
      assert.match(await page.textContent("#warnings"), /第 2 頁（共 2 頁）未偵測到可抽取文字/);
    });
    if (SHOTS) await page.screenshot({ path: path.join(SHOTS, "ui_mixed_pdf.png"), fullPage: true });

    await step("舊版 .xls 被拒（瀏覽器端檢查）", async () => {
      await page.setInputFiles("#file", { name: "舊報表.xls", mimeType: "application/vnd.ms-excel", buffer: Buffer.from("x") });
      await waitDone(page);
      assert.match(await page.textContent("#statusDetail"), /另存新檔/);
      assert.ok(await page.isDisabled("#download"));
    });

    await step("頁面沒有對外請求", async () => assert.deepEqual(foreign, []));
    console.log(results.join("\n"));
    console.log(`\nE2E 全部通過（${results.length} 項）`);
  } catch (err) {
    console.log(results.join("\n"));
    console.error("✗ 失敗：", err);
    process.exitCode = 1;
  } finally {
    await browser.close();
    proc.kill();
  }
})();
