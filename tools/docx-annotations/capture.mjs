#!/usr/bin/env node
/** DOCX comments / tracked-change gutter study (issue #289). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outDir = path.join(root, "docs/testing/docx-annotations-study/captures");
const mime = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".woff2": "font/woff2", ".svg": "image/svg+xml", ".png": "image/png" };
const APPS = {
  reference: { dir: path.join(root, "tools/extend-reference/dist"), prefix: "/docx-annotations-study.html" },
  subject: { dir: path.join(root, "tools/vue-reference/dist"), prefix: "/docx-annotations-study.html" },
  spec: { dir: path.join(root, "tools"), prefix: "/docx-annotations/spec/index.html" },
};
const ALL_STATES = ["default", "comments-open", "tracked-insert", "tracked-delete", "tracked-format", "both-open", "active-comment", "resolved", "read-only"];
const REFERENCE_STATES = new Set(ALL_STATES);
const SUBJECT_STATES = new Set(ALL_STATES);
const SPEC_STATES = new Set(["comment", "tracked", "resolved"]);
const VIEWPORTS = ["1440x900", "390x844", "390x844:touch"];
const THEMES = ["light", "dark"];
const DOCS = { default: "review-threads.docx", "comments-open": "review-threads.docx", "tracked-insert": "review-tracked-insert.docx", "tracked-delete": "review-tracked-delete.docx", "tracked-format": "review-threads.docx", "both-open": "review-threads.docx", "active-comment": "review-threads.docx", resolved: "review-threads-resolved.docx", "read-only": "review-threads.docx" };
function arg(name, fallback) { const i = process.argv.indexOf(name); return i >= 0 ? process.argv[i + 1] : fallback; }
function parseViewport(spec) { const [size, mode] = spec.split(":"); const [width, height] = size.split("x").map(Number); return { width, height, touch: mode === "touch", name: spec }; }
function serve(dirname) { return new Promise((resolve) => { const server = createServer((req, res) => { const url = new URL(req.url ?? "/", "http://127.0.0.1"); const file = path.join(dirname, decodeURIComponent(url.pathname)); if (!existsSync(file) || statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; } res.writeHead(200, { "content-type": mime[path.extname(file)] ?? "application/octet-stream" }); createReadStream(file).pipe(res); }); server.listen(0, "127.0.0.1", () => resolve(server)); }); }
async function loadPlaywright() { return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href); }

function cardUnionInPage(cards) {
  const rs = cards.map((e) => e.getBoundingClientRect()).filter((r) => r.width > 1 && r.height > 1);
  if (!rs.length) return null;
  const left = Math.min(...rs.map((r) => r.left)); const right = Math.max(...rs.map((r) => r.right));
  const top = Math.min(...rs.map((r) => r.top)); const bottom = Math.max(...rs.map((r) => r.bottom));
  return { x: left, y: top, width: right - left, height: bottom - top, top, right, bottom, left };
}
const CLIP_SCRIPT = () => {
  const cardUnion = (cards) => { const rs = cards.map((e) => e.getBoundingClientRect()).filter((r) => r.width > 1 && r.height > 1); if (!rs.length) return null; const left = Math.min(...rs.map((r) => r.left)); const right = Math.max(...rs.map((r) => r.right)); const top = Math.min(...rs.map((r) => r.top)); const bottom = Math.max(...rs.map((r) => r.bottom)); return { x: left, y: top, width: right - left, height: bottom - top, top, right, bottom, left }; };
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: r.x, y: r.y, width: r.width, height: r.height, top: r.top, right: r.right, bottom: r.bottom, left: r.left }; };
  const specCard = document.querySelector("[data-spec-card].card, [data-spec-card]");
  const subjectGutter = document.querySelector("[data-docx-annotation-gutter]");
  const refCards = [...document.querySelectorAll("div.relative.flex.flex-col.border.bg-card")].filter((e) => visible(e) && /Comment|Inserted|Removed|Format|Resolved|Moved/.test(e.textContent ?? ""));
  const gutter = subjectGutter ?? null;
  const cards = subjectGutter ? [...subjectGutter.querySelectorAll("[data-docx-gutter-card-id]")] : refCards;
  const page = document.querySelector("[data-docx-page-wrapper]");
  let r;
  if (specCard && visible(specCard)) r = rect(specCard);
  else if (gutter && visible(gutter)) r = rect(gutter);
  else r = cardUnion(cards) ?? (page ? rect(page) : { x: 0, y: 0, width: 1, height: 1, top: 0, right: 1, bottom: 1, left: 0 });
  return { gutter: gutter ? rect(gutter) : null, cards: cards.map(rect), union: specCard ? { x: r.x, y: r.y, width: r.width, height: r.height } : { x: Math.max(0, r.x - 8), y: Math.max(0, r.y - 8), width: r.width + 16, height: r.height + 16 } };
};
const METRICS_SCRIPT = () => {
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: Math.round(r.x), y: Math.round(r.y), width: Math.round(r.width), height: Math.round(r.height), top: Math.round(r.top), right: Math.round(r.right), bottom: Math.round(r.bottom), left: Math.round(r.left) }; };
  const subjectGutter = document.querySelector("[data-docx-annotation-gutter]");
  const refCards = [...document.querySelectorAll("div.relative.flex.flex-col.border.bg-card")].filter((e) => visible(e) && /Comment|Inserted|Removed|Format|Resolved|Moved/.test(e.textContent ?? ""));
  const gutter = subjectGutter ?? null;
  const cards = subjectGutter ? [...subjectGutter.querySelectorAll("[data-docx-gutter-card-id]")] : refCards;
  return {
    gutter: gutter ? rect(gutter) : null,
    mode: gutter?.getAttribute("data-docx-annotation-gutter-mode") ?? null,
    cards: cards.map((e) => ({ rect: rect(e), text: (e.textContent ?? "").trim().replace(/\s+/g, " ").slice(0, 100), cls: String(e.className).slice(0, 90) })),
    toggles: [...document.querySelectorAll("button[aria-label='Show comments'],button[aria-label='Show tracked changes'],[data-testid='editor-toggle-comments'],[data-testid='editor-toggle-tracked-changes']")].map((e) => ({ label: e.getAttribute("aria-label"), testid: e.getAttribute("data-testid"), pressed: e.getAttribute("aria-pressed"), expanded: e.getAttribute("aria-expanded") })),
    page: document.querySelector("[data-docx-page-wrapper]") ? rect(document.querySelector("[data-docx-page-wrapper]")) : null,
  };
};
async function clickIf(page, selector) { const l = page.locator(selector).first(); if (await l.count()) { await l.click({ force: true }); return true; } return false; }
async function applyState(page, app, state) {
  if (state === "comments-open" || state === "active-comment" || state === "resolved" || state === "both-open" || state === "read-only") {
    if (app === "reference") await clickIf(page, '[aria-label="Show comments"]');
  }
  if (state === "tracked-insert" || state === "tracked-delete" || state === "tracked-format" || state === "both-open" || state === "read-only") {
    if (app === "reference") await clickIf(page, '[aria-label="Show tracked changes"]');
  }
  if (state === "read-only" && app === "reference") await clickIf(page, '[aria-label="Switch to read-only"]');
  await page.waitForTimeout(900);
  if (app === "reference" && page.viewportSize().width <= 640 && !["default", "tracked-insert"].includes(state)) {
    await page.evaluate(() => {
      for (const el of document.querySelectorAll("*")) {
        if (el.scrollWidth > el.clientWidth + 24 && el.clientWidth > 100) el.scrollLeft = el.scrollWidth;
      }
    });
    await page.waitForTimeout(300);
  }
  if (state === "active-comment") { const card = page.locator("[data-docx-annotation-gutter] [data-docx-gutter-card-id], .pointer-events-auto.box-border").first(); if (await card.count()) await card.click({ force: true }); await page.waitForTimeout(300); }
}
async function capture(page, app, viewport, theme, state) {
  const doc = DOCS[state] ?? "review-threads.docx";
  const params = new URLSearchParams({ theme, state, doc });
  await page.goto(`${page.__origin}${page.__prefix}?${params}`, { waitUntil: "networkidle" });
  await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true", { timeout: 30000 });
  await page.waitForTimeout(2200);
  await applyState(page, app, state);
  const geometry = await page.evaluate(CLIP_SCRIPT);
  const metrics = await page.evaluate(METRICS_SCRIPT);
  const clip = { x: Math.round(geometry.union.x), y: Math.round(geometry.union.y), width: Math.max(1, Math.round(geometry.union.width)), height: Math.max(1, Math.round(geometry.union.height)) };
  const relative = path.join(app, viewport.name, theme, `${state}.png`); const target = path.join(outDir, relative);
  mkdirSync(path.dirname(target), { recursive: true });
  await page.screenshot({ path: target, clip });
  return { app, state, theme, viewport: viewport.name, screenshot: path.relative(root, target), clip, geometry, metrics };
}
async function main() {
  const appFilter = (arg("--app", "reference,subject") ?? "").split(",").filter(Boolean);
  const stateFilter = new Set((arg("--states", "") ?? "").split(",").filter(Boolean));
  const viewportFilter = new Set((arg("--viewports", VIEWPORTS.join(",")) ?? "").split(",").filter(Boolean));
  const themeFilter = new Set((arg("--themes", THEMES.join(",")) ?? "").split(",").filter(Boolean));
  const { chromium } = await loadPlaywright(); const browser = await chromium.launch();
  const servers = {}; for (const app of appFilter) servers[app] = await serve(APPS[app].dir);
  const entries = [];
  try {
    for (const app of appFilter) {
      const supported = app === "reference" ? REFERENCE_STATES : app === "subject" ? SUBJECT_STATES : SPEC_STATES;
      const states = app === "spec" ? [...SPEC_STATES] : ALL_STATES;
      for (const viewportName of VIEWPORTS) {
        if (!viewportFilter.has(viewportName)) continue;
        const viewport = parseViewport(viewportName);
        for (const theme of THEMES) {
          if (!themeFilter.has(theme)) continue;
          for (const state of states) {
            if (stateFilter.size && !stateFilter.has(state)) continue;
            if (!supported.has(state)) continue;
            const context = await browser.newContext({ viewport: { width: viewport.width, height: viewport.height }, deviceScaleFactor: 2, hasTouch: viewport.touch, colorScheme: theme });
            const page = await context.newPage();
            page.__origin = `http://127.0.0.1:${servers[app].address().port}`; page.__prefix = APPS[app].prefix;
            try { const entry = await capture(page, app, viewport, theme, state); entries.push(entry); console.log(`  ${app} ${viewportName} ${theme} ${state} → ${entry.clip.width}x${entry.clip.height}`); }
            catch (error) { console.log(`  ${app} ${viewportName} ${theme} ${state} → ERROR ${error.message}`); entries.push({ app, state, theme, viewport: viewportName, error: error.message }); }
            finally { await context.close(); }
          }
        }
      }
    }
  } finally { await browser.close(); for (const server of Object.values(servers)) server.close(); }
  const log = { generatedAt: new Date().toISOString(), states: [...new Set(entries.map((e) => e.state))], entries };
  mkdirSync(outDir, { recursive: true }); writeFileSync(path.join(outDir, "capture-log.json"), `${JSON.stringify(log, null, 2)}\n`);
  console.log(`\n▸ ${entries.length} captures`); console.log(`▸ ${path.relative(root, path.join(outDir, "capture-log.json"))}`);
}
main().catch((error) => { console.error(error); process.exit(1); });
