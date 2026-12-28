import { chromium } from "playwright";
import { mkdir, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { assertProjectBrowser, getDebuggerAddress } from "../../../shared/browser_runtime.mjs";

const REPORT_URL_RE = /^https:\/\/www\.sellersprite\.com\/v3\/custom-market-research\/\d+\/\d+\/?$/;
const CHARTS = [
  ["review", "评分数分布"],
  ["rating", "评分值分布"],
  ["price", "价格分布"],
];

function parseArgs(argv) {
  const args = {};
  for (let index = 2; index < argv.length; index += 1) {
    if (!argv[index].startsWith("--")) continue;
    args[argv[index].slice(2)] = argv[index + 1];
    index += 1;
  }
  return args;
}

function log(message) {
  console.error(`[market-report] ${new Date().toISOString()} ${message}`);
}

function normalize(text) {
  return String(text || "").replace(/\s+/g, " ").trim();
}

async function connectBrowser(address) {
  const version = await fetch(`http://${address}/json/version`);
  if (!version.ok) throw new Error(`项目浏览器CDP返回HTTP ${version.status}`);
  const body = await version.json();
  if (!body.webSocketDebuggerUrl) throw new Error("项目浏览器没有返回WebSocket地址");
  return chromium.connectOverCDP(assertProjectBrowser(body.webSocketDebuggerUrl), { timeout: 30_000 });
}

async function findAmazonPage(context, amazonUrl) {
  const pages = context.pages();
  const exact = pages.find((page) => page.url() === amazonUrl);
  if (exact) return exact;
  const amazonPages = pages.filter((page) => page.url().startsWith("https://www.amazon."));
  if (amazonPages.length === 1) return amazonPages[0];
  throw new Error(`未找到唯一的Amazon集合页，请检查项目浏览器中的页面：${amazonPages.map((page) => page.url()).join(" | ")}`);
}

async function clickMarketAnalysis(page) {
  const tag = page.locator("span.el-tag__content").filter({ hasText: /^市场分析$/ }).first();
  await tag.waitFor({ state: "visible", timeout: 20_000 });
  await tag.click({ force: true });
  await page.waitForTimeout(500);
}

async function clickLoadIfNeeded(page) {
  const status = page.locator("span").filter({ hasText: /当前页面样本数为|加载前100商品/ }).first();
  const load = page.locator("div.btn.btn-green").filter({ hasText: /^加载$/ }).first();
  if (await status.count() && await load.isVisible().catch(() => false)) {
    log("当前样本不足，点击市场分析面板中的“加载”");
    await load.click({ force: true });
  }
}

async function waitForGenerated(page, timeoutMs) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const text = normalize(await page.locator("body").innerText().catch(() => ""));
    if (text.includes("报告生成中")) {
      await page.waitForTimeout(5_000);
      continue;
    }
    const generated = text.includes("市场分析报告已生成");
    const button = page.locator("#content-ext-main .btn.btn-green").filter({ hasText: /^立即查看$/ }).first();
    if (generated && await button.isVisible().catch(() => false)) return button;
    await page.waitForTimeout(2_000);
  }
  throw new Error("市场报告生成超时：未在期限内发现可见的“立即查看”按钮");
}

async function clickViewAndGetReport(context, amazonPage, button) {
  const before = new Set(context.pages());
  await button.click({ force: true });
  const deadline = Date.now() + 30_000;
  while (Date.now() < deadline) {
    const report = context.pages().find((page) => REPORT_URL_RE.test(page.url()));
    if (report) return { page: report, created: !before.has(report) };
    for (const page of context.pages()) {
      if (page === amazonPage || before.has(page)) continue;
      if (REPORT_URL_RE.test(page.url())) return { page, created: true };
    }
    await amazonPage.waitForTimeout(1_000);
  }
  throw new Error("已点击“立即查看”，但未发现卖家精灵市场报告页");
}

async function closeReportPopup(page) {
  const close = page.locator(".solve-img-load-close").first();
  if (await close.count() && await close.isVisible().catch(() => false)) {
    await close.click({ force: true }).catch(() => {});
    await page.waitForTimeout(300);
  }
}

async function captureCharts(page, outputDir, loadedCount) {
  await mkdir(outputDir, { recursive: true });
  const manifest = { report_url: page.url(), loaded_count: loadedCount ?? null, charts: {} };
  await page.waitForLoadState("domcontentloaded").catch(() => {});
  await page.waitForTimeout(1_000);
  await closeReportPopup(page);
  for (const [key, label] of CHARTS) {
    const heading = page.locator("strong").filter({ hasText: new RegExp(`^${label}$`) }).first();
    await heading.waitFor({ state: "attached", timeout: 30_000 });
    const section = heading.locator("xpath=ancestor::*[.//canvas][1]");
    const text = await section.innerText();
    const count = text.match(/样本商品数\s*:\s*(\d+)/);
    if (!count) throw new Error(`${label}缺少实际样本数，不能用空图替代`);
    const canvas = section.locator("canvas");
    if (await canvas.count() !== 1) throw new Error(`${label}没有唯一的图表画布`);
    await canvas.scrollIntoViewIfNeeded();
    await page.waitForTimeout(300);
    const box = await canvas.boundingBox();
    if (!box || Math.min(box.width, box.height) < 100) throw new Error(`${label}画布未完成绘制`);
    const image = path.resolve(outputDir, `${key}.png`);
    await canvas.screenshot({ path: image });
    if ((await stat(image)).size < 1_000) throw new Error(`${label}截图文件异常`);
    manifest.charts[key] = {
      label,
      sample_count: Number(count[1]),
      image,
      pixels: [Math.round(box.width), Math.round(box.height)],
    };
    log(`${label}已保存，样本数 ${count[1]}`);
  }
  await writeFile(path.join(outputDir, "manifest.json"), `${JSON.stringify(manifest, null, 2)}\n`, "utf8");
  return manifest;
}

async function run(args) {
  if (!args["amazon-url"] || !args["output-dir"]) {
    throw new Error("用法：node run_sellersprite_market_report.mjs --amazon-url 集合链接 --output-dir 三图目录 [--loaded-count 数量] [--cdp 地址]");
  }
  const address = args.cdp || getDebuggerAddress();
  const browser = await connectBrowser(address);
  const context = browser.contexts()[0];
  const amazonPage = await findAmazonPage(context, args["amazon-url"]);
  let reportPage;
  let closeReport = false;
  try {
    await clickMarketAnalysis(amazonPage);
    await clickLoadIfNeeded(amazonPage);
    const view = await waitForGenerated(amazonPage, 180_000);
    const report = await clickViewAndGetReport(context, amazonPage, view);
    reportPage = report.page;
    closeReport = report.created;
    await reportPage.bringToFront();
    const manifest = await captureCharts(reportPage, path.resolve(args["output-dir"]), args["loaded-count"] ? Number(args["loaded-count"]) : null);
    console.log(JSON.stringify(manifest, null, 2));
  } catch (error) {
    const diagnostic = {
      amazon_url: amazonPage.url(),
      report_url: reportPage?.url() || null,
      page_text: normalize(await amazonPage.locator("body").innerText().catch(() => "")).slice(0, 3_000),
      error: error?.message || String(error),
    };
    await mkdir(path.resolve(args["output-dir"]), { recursive: true });
    await writeFile(path.resolve(args["output-dir"], "market-report-diagnostic.json"), `${JSON.stringify(diagnostic, null, 2)}\n`, "utf8");
    throw error;
  } finally {
    // 只关闭本脚本新打开并且已完成取证的报告页，保留Amazon集合页和失败现场。
    if (closeReport && reportPage && REPORT_URL_RE.test(reportPage.url())) await reportPage.close().catch(() => {});
    await browser.close();
  }
}

run(parseArgs(process.argv)).catch((error) => {
  console.error(`[market-report] ERROR ${error?.stack || error}`);
  process.exitCode = 1;
});
