#!/usr/bin/env node
/**
 * Capture the upstream reference viewer's geometry for one case, so the
 * deviation can be attributed: "our bug" vs "shared DOM-layout ceiling".
 *
 * Requires the vendored reference app to be running (it renders the pinned
 * @extend-ai/react-docx build):
 *   pnpm --filter @aou/extend-reference dev      # http://localhost:4179
 *
 * Usage:
 *   node tools/word-oracle/capture-upstream.mjs --case chinese-mixed
 */
import { chromium } from "playwright";
import { copyFileSync, existsSync, mkdirSync, writeFileSync } from "node:fs";
import path from "node:path";

function parseArgs(argv) {
  const options = {
    baseUrl: process.env.REFERENCE_BASE_URL ?? "http://localhost:4179",
    route: "/route.html",
    viewport: "1440x900",
    timeout: 180000,
    settle: 150,
  };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    const value = () => argv[++i];
    switch (arg) {
      case "--case": options.caseId = value(); break;
      case "--docx": options.docx = value(); break;
      case "--base-url": options.baseUrl = value(); break;
      case "--route": options.route = value(); break;
      case "--out": options.out = value(); break;
      case "--timeout": options.timeout = Number(value()); break;
      case "-h":
      case "--help": options.help = true; break;
      default: throw new Error(`unknown argument: ${arg}`);
    }
  }
  return options;
}

const options = parseArgs(process.argv.slice(2));
if (options.help || !options.caseId) {
  console.log("usage: node tools/word-oracle/capture-upstream.mjs --case <id> [--base-url <url>] [--out <path>]");
  process.exit(options.help ? 0 : 2);
}

const docxPath = path.resolve(
  options.docx ?? (existsSync(`tests/fidelity-corpus/sources/${options.caseId}.docx`)
    ? `tests/fidelity-corpus/sources/${options.caseId}.docx`
    : `tests/fidelity-corpus/sources/external/${options.caseId}.docx`)
);
if (!existsSync(docxPath)) {
  console.error(`missing docx: ${docxPath}`);
  process.exit(2);
}
const outPath = path.resolve(options.out ?? `output/upstream/${options.caseId}.json`);
const publicDir = path.resolve("tools/extend-reference/public/fidelity");
mkdirSync(publicDir, { recursive: true });
copyFileSync(docxPath, path.join(publicDir, `${options.caseId}.docx`));
const [viewportWidth, viewportHeight] = options.viewport.split("x").map(Number);

/** Same contract as capture-viewer.mjs: scroll the virtualized stack, collect per page. */
async function scanPages({ settle }) {
  const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const surfaces = new Map();
  // Upstream marks paragraphs with data-docx-paragraph-host; the Vue port uses
  // editor-paragraph / the table-cell host attribute instead.
  const MAIN = '[data-docx-paragraph-host], [data-testid="editor-paragraph"], [data-docx-table-cell-paragraph-host="true"]';
  const anchorOf = (host, surfaceRect) => {
    const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!(node.nodeValue ?? "").trim()) continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      const rects = [...range.getClientRects()].filter((rect) => rect.width > 0 && rect.height > 0);
      if (rects.length === 0) continue;
      return { xPx: rects[0].left - surfaceRect.left, yPx: rects[0].top - surfaceRect.top };
    }
    return { xPx: null, yPx: null };
  };
  const collect = () => {
    document.querySelectorAll("[data-docx-page-surface]").forEach((element, fallbackIndex) => {
      const holder = element.closest("[data-docx-page-index]") ?? element;
      const raw = Number(holder.getAttribute("data-docx-page-index"));
      const index = Number.isFinite(raw) ? raw : fallbackIndex;
      const rect = element.getBoundingClientRect();
      const paragraphs = [];
      element.querySelectorAll(MAIN).forEach((host) => {
        paragraphs.push({
          text: (host.innerText || "").replace(/\s+/g, " ").trim(),
          ...anchorOf(host, rect),
        });
      });
      const previous = surfaces.get(index);
      if (!previous || paragraphs.length >= previous.paragraphs.length) {
        surfaces.set(index, { pageIndex: index, widthPx: rect.width, heightPx: rect.height, paragraphs });
      }
    });
  };
  const scroller = document.querySelector(".docx-viewer-root") ??
    document.querySelector("[data-docx-page-surface]")?.parentElement ?? document.scrollingElement;
  await document.fonts.ready;
  collect();
  if (scroller) {
    const step = Math.max(540, Math.floor((scroller.clientHeight || 900) * 0.75));
    const maxScroll = () => Math.max(0, scroller.scrollHeight - scroller.clientHeight);
    for (let top = 0; top <= maxScroll(); top += step) {
      scroller.scrollTop = top;
      scroller.dispatchEvent(new Event("scroll"));
      await sleep(settle);
      collect();
    }
    scroller.scrollTop = 0;
    scroller.dispatchEvent(new Event("scroll"));
    await sleep(settle);
    collect();
  }
  const base = surfaces.size > 0 && Math.min(...surfaces.keys()) === 0 ? 0 : 1;
  const pages = [...surfaces.values()].sort((left, right) => left.pageIndex - right.pageIndex);
  const paragraphs = [];
  for (const page of pages) {
    page.paragraphs.sort((left, right) => (left.yPx ?? 0) - (right.yPx ?? 0) || (left.xPx ?? 0) - (right.xPx ?? 0));
    for (const row of page.paragraphs) {
      paragraphs.push({ index: paragraphs.length + 1, pageIndex: page.pageIndex + base, text: row.text, xPx: row.xPx, yPx: row.yPx });
    }
  }
  return { pages: pages.map((page) => ({ pageIndex: page.pageIndex + base, widthPx: page.widthPx, heightPx: page.heightPx })), paragraphs };
}

const browser = await chromium.launch({ headless: true });
try {
  const context = await browser.newContext({
    viewport: { width: viewportWidth, height: viewportHeight },
    deviceScaleFactor: 1,
    locale: "zh-CN",
    timezoneId: "Asia/Shanghai",
  });
  const page = await context.newPage();
  const url = `${options.baseUrl.replace(/\/$/, "")}${options.route}?route=docx-viewer&doc=/fidelity/${options.caseId}.docx&theme=light&zoom=100`;
  await page.goto(url, { waitUntil: "load", timeout: options.timeout });
  await page.waitForSelector("[data-docx-page-surface]", { state: "attached", timeout: options.timeout });
  const geometry = await page.evaluate(scanPages, { settle: options.settle });
  const viewer = {
    schemaVersion: 1,
    caseId: options.caseId,
    source: { path: path.basename(docxPath) },
    renderer: {
      kind: "upstream-react-docx",
      viewport: { width: viewportWidth, height: viewportHeight },
      deviceScaleFactor: 1,
      locale: "zh-CN",
      capturedAt: new Date().toISOString(),
      url,
    },
    pageCount: geometry.pages.length,
    pages: geometry.pages,
    paragraphCount: geometry.paragraphs.length,
    paragraphs: geometry.paragraphs,
  };
  mkdirSync(path.dirname(outPath), { recursive: true });
  writeFileSync(outPath, `${JSON.stringify(viewer, null, 2)}\n`, "utf8");
  console.log(`captured upstream ${options.caseId}: ${viewer.pageCount} pages, ${viewer.paragraphCount} paragraphs`);
  console.log(`wrote ${outPath}`);
} finally {
  await browser.close();
}
