// 瀏覽器端到端測試（開發用）：選檔 → 選格式 → 轉檔 → 下載，六條路徑及錯誤情況。
// 執行：node tests/e2e_browser.cjs [輸出資料夾（截圖及下載檔）]
// 預設在兩個視窗各跑一次全套：電腦 1280×800、手機 390×844（觸控）。
// 環境變數 KARY_VIEWPORTS：只跑指定視窗，例如 KARY_VIEWPORTS=390x844
// 環境變數 KARY_URL：測試已在運行的伺服器（例如斷網測試）；未設定則自行啟動。
// 環境變數 KARY_SERVER=cloud：改為啟動 Vercel 雲端版（kary_cloud，精簡引擎），並檢查雲端提示。
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const fs = require("fs");
const path = require("path");
const assert = require("assert/strict");

const ROOT = path.resolve(__dirname, "..");
const FIX = path.join(__dirname, "fixtures");
const PY = process.env.PYTHON || path.join(ROOT, ".venv", process.platform === "win32" ? "Scripts/python.exe" : "bin/python");
const OUT = process.argv[2];
const CLOUD = process.env.KARY_SERVER === "cloud";

function startServer() {
  if (process.env.KARY_URL) return Promise.resolve({ proc: null, url: process.env.KARY_URL.replace(/\/?$/, "/") });
  return new Promise((resolve, reject) => {
    const port = String(18000 + Math.floor(Math.random() * 2000));
    const proc = CLOUD
      ? spawn(PY, ["-m", "kary_cloud.dev", "--port", port], { cwd: path.resolve(ROOT, "..") })
      : spawn(PY, ["app.py", "--port", port, "--no-browser"], { cwd: ROOT });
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

// 頁面不可出現水平捲動（破版）
async function assertNoHScroll(page, where) {
  const m = await page.evaluate(() => {
    const de = document.documentElement, dev = document.getElementById("device");
    const wide = [...document.querySelectorAll("main *")].filter((el) => {
      const r = el.getBoundingClientRect();
      return r.width > 0 && r.right > de.clientWidth + 1 && getComputedStyle(el).position !== "fixed";
    }).slice(0, 3).map((el) => el.tagName + (el.id ? "#" + el.id : "") + "." + el.className);
    return { sw: de.scrollWidth, cw: de.clientWidth, dsw: dev.scrollWidth, dcw: dev.clientWidth, wide };
  });
  assert.ok(m.sw <= m.cw && m.dsw <= m.dcw, `${where}：出現水平捲動 ${JSON.stringify(m)}`);
}

const VIEWPORTS = (process.env.KARY_VIEWPORTS || "1280x800,390x844").split(",").map((v) => {
  const [width, height] = v.trim().split("x").map(Number);
  return { width, height, mobile: width < 700, tag: `${width}x${height}` };
});

(async () => {
  const { proc, url } = await startServer();
  // Linux 上 Chromium 依 locale 判斷檔名編碼；POSIX locale 會把中文檔名改成 "download"（Windows / macOS 無此問題）
  const browser = await chromium.launch({ env: { ...process.env, LANG: "C.UTF-8", LC_ALL: "C.UTF-8" } });
  let total = 0;
  try {
    for (const vp of VIEWPORTS) total += await suite(browser, url, vp);
    console.log(`\nE2E 全部通過（${VIEWPORTS.map((v) => v.tag).join("、")}，共 ${total} 項）`);
  } catch (err) {
    console.error("✗ 失敗：", err);
    process.exitCode = 1;
  } finally {
    await browser.close();
    if (proc) proc.kill();
  }
})();

async function suite(browser, url, vp) {
  console.log(`\n=== 視窗 ${vp.tag}${vp.mobile ? "（手機、觸控）" : "（電腦）"} ===`);
  const context = await browser.newContext({
    acceptDownloads: true, deviceScaleFactor: OUT ? 2 : 1, viewport: { width: vp.width, height: vp.height },
    isMobile: vp.mobile, hasTouch: vp.mobile,
  });
  await context.grantPermissions(["clipboard-read", "clipboard-write"], { origin: url.replace(/\/$/, "") });
  const page = await context.newPage();
  const foreign = [], failed = [];
  page.on("request", (req) => { const u = req.url(); if (!u.startsWith(url) && !u.startsWith("blob:") && !u.startsWith("data:")) foreign.push(u); });
  page.on("requestfailed", (req) => failed.push(req.url()));
  const results = [];
  const step = async (name, fn) => { await fn(); results.push(`✓ ${name}`); };
  const shot = async (name) => {
    await assertNoHScroll(page, name);
    if (OUT) await page.screenshot({ path: path.join(OUT, `${vp.tag}_${name}`), fullPage: true });
  };

  try {
    await step("頁面載入：未選檔時不可轉檔；顯示「雙向轉檔不等於無損還原」", async () => {
      const res = await page.goto(url);
      assert.equal(res.status(), 200);
      await page.waitForFunction(() => document.querySelectorAll('input[name="target"]').length === 4);
      assert.deepEqual(await enabledTargets(page), []);
      assert.ok(await page.isDisabled("#convert"));
      assert.match(await page.textContent("main"), /雙向轉檔不等於無損還原/);
      await page.evaluate(() => localStorage.removeItem("kary-sim"));
    });

    await step(CLOUD ? "雲端版：頂部顯示「檔案大小上限 4.5 MB」及「檔案會經雲端處理，請勿上傳機密資料」"
                     : "本機版：不顯示雲端提示", async () => {
      assert.equal(await page.isVisible("#cloudNotice"), CLOUD);
      if (CLOUD) {
        const t = await page.textContent("#cloudNotice");
        assert.match(t, /檔案大小上限 4\.5 MB/);
        assert.match(t, /檔案會經雲端處理，請勿上傳機密資料/);
        const top = await page.$eval("#cloudNotice", (el) => el.getBoundingClientRect().top);
        const step1 = await page.$eval(".steps", (el) => el.getBoundingClientRect().top);
        assert.ok(top < step1, "提示要在選檔步驟上方");
        assert.ok(!(await page.innerText("header")).includes("檔案不會傳往外部"));
      }
    });
    await shot("ui_empty.png");

    if (vp.mobile) {
      await step("手機版面：單欄、觸控按鈕 ≥ 44px、隱藏裝置預覽列、選檔按鈕可見", async () => {
        assert.ok(!(await page.isVisible("#simbar")));
        assert.ok(!(await page.isVisible(".only-drag")));
        const pick = await page.$eval(".drop .pick", (el) => el.getBoundingClientRect().height);
        assert.ok(pick >= 40, `選檔按鈕高 ${pick}`);
        const btn = await page.$eval("#convert", (el) => el.getBoundingClientRect());
        assert.ok(btn.height >= 44 && btn.width >= vp.width * 0.8, `轉檔按鈕 ${btn.width}×${btn.height}`);
        const cols = await page.$eval("#formats", (el) => getComputedStyle(el).gridTemplateColumns.split(" ").length);
        assert.equal(cols, 1);
        assert.equal(await page.$eval(".actions", (el) => getComputedStyle(el).position), "sticky");
      });
    } else {
      await step("電腦版面：步驟 1、2 並排；裝置預覽切換 電腦 ↔ 手機 390 px", async () => {
        const [a, b] = await page.$$eval(".steps > section", (els) => els.map((e) => e.getBoundingClientRect().top));
        assert.equal(Math.round(a), Math.round(b), "≥1024px 應並排");
        assert.ok(await page.isVisible(".only-drag"));
        await page.click('#simbar [data-mode="mobile"]');
        assert.equal(await page.$eval("#device", (el) => el.getBoundingClientRect().width), 390);
        assert.match(await page.textContent("#simsize"), /^3[67]\d px$/);  // 390 減外框
        assert.ok(!(await page.isVisible(".only-drag")));
        assert.equal(await page.$eval(".actions", (el) => getComputedStyle(el).position), "sticky");
        await assertNoHScroll(page, "手機預覽");
        if (OUT) await page.screenshot({ path: path.join(OUT, `${vp.tag}_sim_mobile.png`) });
        await page.reload();
        await page.waitForFunction(() => document.querySelectorAll('input[name="target"]').length === 4);
        assert.equal(await page.getAttribute('#simbar [data-mode="mobile"]', "aria-pressed"), "true", "預覽模式應保留");
        await page.click('#simbar [data-mode="desktop"]');
        assert.ok(await page.$eval("#stage", (el) => el.classList.contains("desktop")));
        await page.click('#simbar [data-mode="auto"]');
        assert.equal(await page.$eval("#device", (el) => Math.round(el.getBoundingClientRect().width)), vp.width);
      });
    }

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
      assert.match(await page.textContent("#statusDetail"), CLOUD ? /超過 Markdown\s+4\.5 MB 上限/ : /超過 Markdown\s+5 MB 上限/);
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
    return results.length;
  } catch (err) {
    console.log(results.join("\n"));
    throw new Error(`[${vp.tag}] ${err.message}`, { cause: err });
  } finally {
    await context.close();
  }
}
