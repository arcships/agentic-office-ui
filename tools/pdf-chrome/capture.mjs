#!/usr/bin/env node
/** PDF editor chrome study capture (issue #285). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outDir = path.join(root, "docs/testing/pdf-editor-study/captures");
const mime = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".pdf": "application/pdf", ".woff2": "font/woff2", ".wasm": "application/wasm", ".svg": "image/svg+xml", ".png": "image/png" };
function dir(relative, prefix) { return { dir: path.join(root, relative), prefix }; }
const APPS = {
  reference: dir("tools/extend-reference/dist", "/pdf-editor-study.html"),
  subject: dir("tools/vue-reference/dist", "/pdf-editor-study.html"),
  spec: dir("tools", "/pdf-chrome/spec/index.html"),
};
const ALL_STATES = ["default", "focus", "left-open", "right-open", "search-open", "more-open", "zoom-open", "page-edit", "properties-dialog", "shortcuts-dialog", "mode-view", "mode-sign", "mode-forms", "mode-redact"];
const REFERENCE_STATES = new Set(ALL_STATES);
const SUBJECT_STATES = new Set(ALL_STATES.filter((s) => s !== "zoom-open"));
const SPEC_STATES = new Set(["default", "focus", "mode-view"]);
const VIEWPORTS = ["1440x900", "390x844", "390x844:touch"];
const THEMES = ["light", "dark"];
function arg(name, fallback) { const i = process.argv.indexOf(name); return i >= 0 ? process.argv[i + 1] : fallback; }
function parseViewport(spec) { const [size, mode] = spec.split(":"); const [width, height] = size.split("x").map(Number); return { width, height, touch: mode === "touch", name: spec }; }
function serve(dirname) {
  return new Promise((resolve) => {
    const server = createServer((req, res) => {
      const url = new URL(req.url ?? "/", "http://127.0.0.1");
      const file = path.join(dirname, decodeURIComponent(url.pathname));
      if (!existsSync(file) || statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; }
      res.writeHead(200, { "content-type": mime[path.extname(file)] ?? "application/octet-stream" });
      createReadStream(file).pipe(res);
    });
    server.listen(0, "127.0.0.1", () => resolve(server));
  });
}
async function loadPlaywright() { return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href); }

const CLIP_SCRIPT = () => {
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: r.x, y: r.y, width: r.width, height: r.height, top: r.top, right: r.right, bottom: r.bottom, left: r.left }; };
  const stage = document.querySelector("[data-study-stage]");
  const toolbar = document.querySelector("[data-slot=pdf-editor-toolbar], .pdf-editor-toolbar");
  const ribbon = document.querySelector("[data-slot=pdf-editor-ribbon], .pdf-editor-ribbon");
  const panel = document.querySelector("[data-slot=pdf-editor-left-panel], [data-slot=pdf-editor-right-panel]");
  const popup = [...document.querySelectorAll("[data-slot=popover-content], [data-slot=select-popup], [data-slot=select-content], .office-select__content, [role=menu], [role=search], .pdf-editor-popover")].filter(visible)[0];
  const dialogCard = [...document.querySelectorAll(".pdf-editor-dialog__card")].filter(visible)[0];
  const dialog = dialogCard ?? [...document.querySelectorAll("[role=dialog]")].filter(visible).sort((a, b) => b.getBoundingClientRect().width * b.getBoundingClientRect().height - a.getBoundingClientRect().width * a.getBoundingClientRect().height)[0];
  let rects;
  if (dialog) rects = [dialog];
  else if (panel) rects = [panel];
  else if (popup) rects = [popup];
  else rects = [toolbar, ribbon].filter(Boolean);
  rects = rects.filter(Boolean).map(rect);
  if (!rects.length && stage) rects = [rect(stage)];
  const left = Math.min(...rects.map((r) => r.left)); const right = Math.max(...rects.map((r) => r.right));
  const top = Math.min(...rects.map((r) => r.top)); const bottom = Math.max(...rects.map((r) => r.bottom));
  return {
    toolbar: toolbar ? rect(toolbar) : null, ribbon: ribbon ? rect(ribbon) : null,
    panel: panel ? rect(panel) : null, popup: popup ? rect(popup) : null, dialog: dialog ? rect(dialog) : null,
    union: { x: Math.max(0, left - 8), y: Math.max(0, top - 8), width: Math.min(1440, right + 8) - Math.max(0, left - 8), height: Math.min(900, bottom + 8) - Math.max(0, top - 8) },
  };
};

const METRICS_SCRIPT = () => {
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: Math.round(r.x), y: Math.round(r.y), width: Math.round(r.width), height: Math.round(r.height), top: Math.round(r.top), right: Math.round(r.right), bottom: Math.round(r.bottom), left: Math.round(r.left) }; };
  const pick = (e, ps) => Object.fromEntries(ps.map((p) => [p, getComputedStyle(e)[p]]));
  const toolbar = document.querySelector("[data-slot=pdf-editor-toolbar], .pdf-editor-toolbar");
  const ribbon = document.querySelector("[data-slot=pdf-editor-ribbon], .pdf-editor-ribbon");
  const panel = document.querySelector("[data-slot=pdf-editor-left-panel], [data-slot=pdf-editor-right-panel]");
  const hasRect = (e) => e && typeof e.getBoundingClientRect === "function";
  const toolbarRect = hasRect(toolbar) ? rect(toolbar) : null;
  const ribbonRect = hasRect(ribbon) ? rect(ribbon) : null;
  const buttons = [...document.querySelectorAll("button, select")].filter(visible).map((e) => ({ tag: e.tagName, label: e.getAttribute("aria-label"), text: (e.textContent ?? "").trim().slice(0, 30), disabled: e.disabled === true, rect: rect(e), style: pick(e, ["height", "fontSize", "color", "backgroundColor"]) }));
  const popups = [...document.querySelectorAll("[data-slot=popover-content], [role=menu], [role=search], [role=dialog], .pdf-editor-popover")].filter(visible).map((e) => ({ role: e.getAttribute("role"), slot: e.getAttribute("data-slot"), text: (e.textContent ?? "").trim().slice(0, 100), rect: rect(e) }));
  return {
    theme: document.documentElement.dataset.officeTheme ?? (document.documentElement.classList.contains("dark") ? "dark" : "light"),
    toolbar: toolbarRect,
    ribbon: ribbonRect,
    panel: panel ? rect(panel) : null,
    mode: document.querySelector("[data-mode]")?.getAttribute("data-mode") ?? null,
    page: document.querySelector('[aria-label^="Current page"]') ? { label: document.querySelector('[aria-label^="Current page"]').getAttribute("aria-label"), rect: rect(document.querySelector('[aria-label^="Current page"]')) } : null,
    rows: toolbarRect ? [...new Set(buttons.filter((b) => b.rect.x >= toolbarRect.x && b.rect.bottom <= toolbarRect.bottom + 1).map((b) => b.rect.y))].sort((a, b) => a - b) : [],
    buttons: toolbarRect ? buttons.filter((b) => b.rect.x >= toolbarRect.x && b.rect.bottom <= (ribbonRect ? ribbonRect.bottom : toolbarRect.bottom) + 1) : [],
    popups,
  };
};

async function clickFirst(page, selectors) {
  for (const selector of selectors) {
    const locator = page.locator(selector).first();
    if (await locator.count()) { await locator.click(); return true; }
  }
  return false;
}

async function applyState(page, app, state) {
  if (state === "focus") await page.keyboard.press("Tab");
  else if (state === "left-open") await page.locator('[aria-label="Pages sidebar"]').click();
  else if (state === "right-open") await page.locator('[aria-label="Details panel"]').click();
  else if (state === "search-open") await page.locator('[aria-label="Search"]').click();
  else if (state === "page-edit") await clickFirst(page, ['[aria-label^="Current page"]', '.pdf-editor-page__input']);
  else if (state === "zoom-open") await page.locator('[aria-label="Zoom level"]').click();
  else if (state === "mode-view") await clickFirst(page, ['[aria-label="View"]', 'button[title="View"]']);
  else if (state === "mode-sign") await clickFirst(page, ['[aria-label="Sign"]', 'button[title="Sign"]']);
  else if (state === "mode-forms") await clickFirst(page, ['[aria-label="Forms"]', 'button[title="Forms"]']);
  else if (state === "mode-redact") await clickFirst(page, ['[aria-label="Redact"]', 'button[title="Redact"]']);
  else if (state === "more-open" || state === "properties-dialog" || state === "shortcuts-dialog") {
    await page.locator('button[aria-label="More actions"]').click();
    await page.waitForTimeout(150);
    if (state === "properties-dialog") await clickFirst(page, ['text=Document properties', '[role=menuitem]:has-text("Document properties")']);
    if (state === "shortcuts-dialog") await clickFirst(page, ['text=Keyboard shortcuts', '[role=menuitem]:has-text("Keyboard shortcuts")']);
  }
  await page.waitForTimeout(500);
}

async function capture(page, app, viewport, theme, state) {
  const params = new URLSearchParams({ theme, state });
  await page.goto(`${page.__origin}${page.__prefix}?${params}`, { waitUntil: "networkidle" });
  if (app === "spec") {
    await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true", { timeout: 15000 });
  } else {
    await page.waitForFunction(() => {
      const editor = document.querySelector('[data-slot="pdf-editor"], [data-testid="pdf-editor"]');
      return editor && editor.getAttribute("data-state") === "ready";
    }, { timeout: 30000 });
  }
  await page.waitForTimeout(1600);
  await applyState(page, app, state);
  let geometry;
  try { geometry = await page.evaluate(CLIP_SCRIPT); }
  catch (error) { throw new Error(`CLIP: ${error.stack}`); }
  let metrics;
  try { metrics = await page.evaluate(METRICS_SCRIPT); }
  catch (error) { throw new Error(`METRICS: ${error.stack}`); }
  const clip = { x: Math.round(geometry.union.x), y: Math.round(geometry.union.y), width: Math.max(1, Math.round(geometry.union.width)), height: Math.max(1, Math.round(geometry.union.height)) };
  const relative = path.join(app, viewport.name, theme, `${state}.png`);
  const target = path.join(outDir, relative);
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
      for (const viewportName of VIEWPORTS) {
        if (!viewportFilter.has(viewportName)) continue;
        const viewport = parseViewport(viewportName);
        for (const theme of THEMES) {
          if (!themeFilter.has(theme)) continue;
          for (const state of ALL_STATES) {
            if (stateFilter.size && !stateFilter.has(state)) continue;
            if (!supported.has(state)) continue;
            const context = await browser.newContext({ viewport: { width: viewport.width, height: viewport.height }, deviceScaleFactor: 2, hasTouch: viewport.touch, isMobile: false, colorScheme: theme });
            const page = await context.newPage();
            page.__origin = `http://127.0.0.1:${servers[app].address().port}`; page.__prefix = APPS[app].prefix;
            try {
              const entry = await capture(page, app, viewport, theme, state);
              entries.push(entry); console.log(`  ${app} ${viewportName} ${theme} ${state} → ${entry.clip.width}x${entry.clip.height}`);
            } catch (error) {
              console.log(`  ${app} ${viewportName} ${theme} ${state} → ERROR ${error.message}`);
              entries.push({ app, state, theme, viewport: viewportName, error: error.message });
            } finally { await context.close(); }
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
