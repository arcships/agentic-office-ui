#!/usr/bin/env node
/**
 * Page-count gate over the whole corpus: Office page count (from the dataset
 * index) vs our viewer's declared page count.
 *
 * Page count is the cheapest, strongest fidelity signal: a document that lays
 * out on 7 pages in Word and 6 in the viewer is wrong beyond pixel noise. This
 * run needs no Word and no scrolling: the viewer publishes its declared count on
 * the root element once pagination converges.
 *
 * Usage:
 *   node tools/word-oracle/run-page-count.mjs [--dir output/corpus/napierone]
 *     [--concurrency 4] [--limit 200] [--out output/page-count/results.json]
 */
import { chromium } from "playwright";
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import path from "node:path";

const options = {
  dir: "output/corpus/napierone",
  concurrency: 4,
  limit: 0,
  out: "output/page-count/results.json",
  baseUrl: process.env.FIDELITY_BASE_URL ?? "http://localhost:5173",
  timeout: 60000,
};
for (let i = 2; i < process.argv.length; i += 1) {
  const arg = process.argv[i];
  const value = () => process.argv[++i];
  if (arg === "--dir") options.dir = value();
  else if (arg === "--concurrency") options.concurrency = Number(value());
  else if (arg === "--limit") options.limit = Number(value());
  else if (arg === "--out") options.out = value();
  else if (arg === "--base-url") options.baseUrl = value();
  else throw new Error(`unknown argument: ${arg}`);
}

function readCsv(file) {
  const text = readFileSync(file, "utf8").replace(/^\uFEFF/, "");
  const [headerLine, ...lines] = text.split(/\r?\n/).filter(Boolean);
  const header = headerLine.split(",");
  return lines.map((line) => {
    const cells = line.split(",");
    const row = {};
    header.forEach((key, index) => { row[key] = cells[index]; });
    return row;
  });
}

// Office page counts come from the dataset index: no PDF download, no Word.
const renders = readCsv("output/office-pages/.cache/index/renders.csv");
const officePages = new Map();
for (const row of renders) {
  if (row.format !== "docx" || row.source !== "napierone") continue;
  const name = path.basename(String(row.document ?? ""));
  if (!name) continue;
  const pages = Number(row.pages);
  if (!Number.isFinite(pages) || pages <= 0) continue;
  const method = row.method ?? "";
  const current = officePages.get(name);
  // Prefer the EMF render when both exist; page counts agree in practice.
  if (!current || (method === "emf" && current.method !== "emf")) officePages.set(name, { pages, method });
}

let files = readdirSync(options.dir).filter((name) => name.endsWith(".docx")).sort();
if (options.limit > 0) files = files.slice(0, options.limit);
files = files.filter((name) => officePages.has(name));
console.log(`cases with an Office page count: ${files.length} (of ${readdirSync(options.dir).filter((n) => n.endsWith(".docx")).length} on disk)`);

const browser = await chromium.launch({ headless: true });
const results = [];
let cursor = 0;
const startedAt = Date.now();

async function worker() {
  const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, locale: "zh-CN", timezoneId: "Asia/Shanghai" });
  const page = await context.newPage();
  await page.goto(`${options.baseUrl}/#/docx-viewer`, { waitUntil: "load", timeout: options.timeout });
  while (cursor < files.length) {
    const name = files[cursor++];
    const expected = officePages.get(name).pages;
    try {
      await page.setInputFiles('[data-testid="docx-file-input"]', path.resolve(options.dir, name));
      await page.waitForSelector('[data-testid="page-status"][data-state="ready"]', { timeout: options.timeout });
      const declared = await page.waitForFunction(() => {
        const root = document.querySelector(".docx-viewer-root");
        const state = root?.dataset.docxPaginationState;
        const count = Number(root?.dataset.docxPageCount);
        if ((state === "converged" || state === "ready") && Number.isFinite(count) && count > 0) return count;
        return false;
      }, { timeout: options.timeout }).then((handle) => handle.jsonValue());
      results.push({ case: path.basename(name, ".docx"), office: expected, ours: declared, delta: declared - expected, method: officePages.get(name).method });
    } catch (error) {
      // Classify the failure so the 7% unreadable set becomes actionable:
      // an import that never finishes, pagination that never converges, an
      // explicit error state, or something else.
      let kind = "exception";
      let detail = String(error).slice(0, 160);
      try {
        const state = await page.evaluate(() => ({
          status: document.querySelector('[data-testid="page-status"]')?.getAttribute("data-state") ?? null,
          pagination: document.querySelector(".docx-viewer-root")?.dataset.docxPaginationState ?? null,
          message: document.querySelector('[data-testid="docx-page-error"]')?.textContent?.trim() ?? null,
          pages: document.querySelectorAll("[data-docx-page-surface]").length,
        }));
        if (state.status === "error") { kind = "error-state"; detail = (state.message ?? "").slice(0, 160); }
        else if (state.status === "ready" && state.pagination !== "converged") kind = "pagination-not-converged";
        else if (state.status === "loading") kind = "import-timeout";
        else if (state.pages === 0) kind = "nothing-rendered";
        detail = `${detail} | status=${state.status} pagination=${state.pagination} pages=${state.pages}`;
      } catch {}
      results.push({ case: path.basename(name, ".docx"), office: expected, ours: null, failure: kind, error: detail });
    }
    const done = results.length;
    if (done % 25 === 0) {
      const perMinute = done / ((Date.now() - startedAt) / 60000);
      console.log(`progress ${done}/${files.length} (${perMinute.toFixed(1)}/min)`);
    }
  }
  await context.close();
}

await Promise.all(Array.from({ length: options.concurrency }, () => worker()));
await browser.close();

mkdirSync(path.dirname(path.resolve(options.out)), { recursive: true });
writeFileSync(path.resolve(options.out), `${JSON.stringify({ generatedAt: new Date().toISOString(), cases: results }, null, 2)}\n`, "utf8");

const measured = results.filter((row) => typeof row.ours === "number");
const exact = measured.filter((row) => row.delta === 0).length;
const fewer = measured.filter((row) => row.delta < 0).length;
const more = measured.filter((row) => row.delta > 0).length;
const failures = results.length - measured.length;
console.log(`measured ${measured.length}/${results.length}: exact ${exact} (${((exact / measured.length) * 100).toFixed(1)}%), fewer ${fewer}, more ${more}, unreadable ${failures}`);
const failureKinds = {};
for (const row of results) if (row.failure) failureKinds[row.failure] = (failureKinds[row.failure] ?? 0) + 1;
if (Object.keys(failureKinds).length > 0) console.log(`failure kinds: ${JSON.stringify(failureKinds)}`);
const worst = [...measured].sort((a, b) => Math.abs(b.delta) - Math.abs(a.delta)).slice(0, 15);
for (const row of worst) console.log(`  ${row.case}: office ${row.office} vs ours ${row.ours} (${row.delta >= 0 ? "+" : ""}${row.delta})`);
