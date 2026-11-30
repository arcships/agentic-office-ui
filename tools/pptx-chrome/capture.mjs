#!/usr/bin/env node
/** PPTX viewer chrome study capture (issue #281). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outDir = path.join(root, "docs/testing/pptx-chrome-study/captures");
const mime = {
  ".html": "text/html", ".js": "text/javascript", ".css": "text/css",
  ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  ".woff2": "font/woff2", ".wasm": "application/wasm", ".svg": "image/svg+xml", ".png": "image/png",
};
const APPS = {
  reference: dir("tools/extend-reference/dist"),
  subject: dir("tools/vue-reference/dist"),
  spec: dir("tools"),
};
function dir(relative) { return { dir: path.join(root, relative), prefix: relative.endsWith("tools") ? "/pptx-chrome/spec/index.html" : "/pptx-viewer-study.html" }; }

const ALL_STATES = ["default", "focus", "zoom-open", "actions-open", "sidebar-open", "slide-edit", "notes", "sorter", "present"];
const REFERENCE_STATES = new Set(["default", "focus", "zoom-open", "actions-open", "sidebar-open", "slide-edit"]);
const SUBJECT_STATES = new Set(ALL_STATES);
const SPEC_STATES = new Set(["default", "focus"]);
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
async function loadPlaywright() {
  return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href);
}

const CLIP_SCRIPT = () => {
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: r.x, y: r.y, width: r.width, height: r.height, top: r.top, right: r.right, bottom: r.bottom, left: r.left }; };
  const toggle = document.querySelector('[aria-label="Toggle thumbnails"], [data-testid="pptx-sidebar-toggle"]');
  let toolbar = toggle;
  while (toolbar && !(toolbar.querySelector?.('[aria-label="Zoom level"]') && toolbar.getBoundingClientRect().height < 200)) toolbar = toolbar.parentElement;
  const popups = [...document.querySelectorAll(
    "[data-slot=select-popup], [data-slot=dropdown-menu-content], [data-slot=select-content], .office-select__content, .pptx-toolbar__menu, [role=menu], [data-testid=pptx-actions-menu]",
  )].filter(visible);
  const sidebar = [...document.querySelectorAll("[data-testid=pptx-sidebar], [aria-label='PowerPoint slides']")]
    .filter(visible)
    .map((e) => e.closest("[data-testid=pptx-sidebar]") ?? e.parentElement ?? e);
  const viewer = document.querySelector('[data-testid="pptx-viewer"]');
  const stage = document.querySelector(".pptx-viewer__stage-wrap, [aria-label='PowerPoint presentation']");
  const sorter = document.querySelector("[data-testid=pptx-sorter]");
  const presenter = document.querySelector("[data-testid=pptx-presenter]");
  const rects = [toolbar, ...popups, ...sidebar, sorter, presenter].filter(Boolean).map((e) => e && "getBoundingClientRect" in e ? rect(e) : null).filter(Boolean);
  if (!rects.length && viewer) rects.push(rect(viewer));
  if (!rects.length && stage) rects.push(rect(stage));
  const left = Math.min(...rects.map((r) => r.left));
  const right = Math.max(...rects.map((r) => r.right));
  const top = Math.min(...rects.map((r) => r.top));
  const bottom = Math.max(...rects.map((r) => r.bottom));
  return { toolbar: toolbar ? rect(toolbar) : null, sidebar: sidebar[0] ?? null, popups: popups.map(rect), viewer: viewer ? rect(viewer) : null, stage: stage ? rect(stage) : null, union: { x: Math.max(0, left - 8), y: Math.max(0, top - 8), width: Math.min(1440, right + 8) - Math.max(0, left - 8), height: Math.min(900, bottom + 8) - Math.max(0, top - 8) } };
};

const METRICS_SCRIPT = () => {
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: Math.round(r.x), y: Math.round(r.y), width: Math.round(r.width), height: Math.round(r.height), top: Math.round(r.top), right: Math.round(r.right), bottom: Math.round(r.bottom), left: Math.round(r.left) }; };
  const pick = (e, ps) => Object.fromEntries(ps.map((p) => [p, getComputedStyle(e)[p]]));
  const toggle = document.querySelector('[aria-label="Toggle thumbnails"], [data-testid="pptx-sidebar-toggle"]');
  let toolbar = toggle;
  while (toolbar && !(toolbar.querySelector?.('[aria-label="Zoom level"]') && toolbar.getBoundingClientRect().height < 200)) toolbar = toolbar.parentElement;
  const sidebar = document.querySelector("[data-testid=pptx-sidebar]") ?? document.querySelector("[aria-label='PowerPoint slides']")?.parentElement;
  const pageControl = document.querySelector('[data-testid="office-page-input"], [aria-label^="Current slide"]');
  const buttons = [...document.querySelectorAll("button")].filter(visible).map((e) => ({ label: e.getAttribute("aria-label"), testId: e.getAttribute("data-testid"), text: (e.textContent ?? "").trim().slice(0, 30), disabled: e.disabled === true, rect: rect(e), style: pick(e, ["height", "fontSize", "backgroundColor", "boxShadow"]) }));
  const popups = [...document.querySelectorAll("[data-slot=select-popup], [data-slot=dropdown-menu-content], [data-slot=select-content], .office-select__content, .pptx-toolbar__menu, [role=menu], [data-testid=pptx-actions-menu]")].filter(visible).map((e) => ({ slot: e.getAttribute("data-slot"), role: e.getAttribute("role"), testId: e.getAttribute("data-testid"), text: (e.textContent ?? "").trim().slice(0, 100), rect: rect(e) }));
  const thumbs = [...document.querySelectorAll("[data-pptx-thumbnail-index], [role=option][aria-label^='Slide ']")].filter(visible).map((e) => ({ text: (e.textContent ?? "").trim().slice(0, 20), rect: rect(e) }));
  return {
    theme: document.documentElement.dataset.officeTheme ?? (document.documentElement.classList.contains("dark") ? "dark" : "light"),
    toolbar: toolbar ? rect(toolbar) : null,
    sidebar: sidebar ? rect(sidebar) : null,
    pageControl: pageControl ? { tag: pageControl.tagName, text: (pageControl.textContent ?? "").trim(), rect: rect(pageControl) } : null,
    rows: [...new Set(buttons.filter((b) => toolbar && b.rect.x >= rect(toolbar).x && b.rect.right <= rect(toolbar).right && b.rect.bottom <= rect(toolbar).bottom + 1).map((b) => b.rect.y))].sort((a, b) => a - b),
    buttons: buttons.filter((b) => toolbar && b.rect.x >= rect(toolbar).x && b.rect.bottom <= rect(toolbar).bottom + 1),
    popups, thumbs,
    sorter: document.querySelector("[data-testid=pptx-sorter]") ? rect(document.querySelector("[data-testid=pptx-sorter]")) : null,
    presenter: document.querySelector("[data-testid=pptx-presenter]") ? rect(document.querySelector("[data-testid=pptx-presenter]")) : null,
    stage: document.querySelector(".pptx-viewer__stage-wrap") ? rect(document.querySelector(".pptx-viewer__stage-wrap")) : null,
  };
};

async function applyState(page, app, state) {
  if (app === "reference") {
    if (state === "focus") await page.keyboard.press("Tab");
    else if (state === "zoom-open") await page.locator('[aria-label="Zoom level"]').click();
    else if (state === "actions-open") await page.locator('[aria-label="Open PowerPoint actions"]').click();
    else if (state === "sidebar-open") await page.locator('[aria-label="Toggle thumbnails"]').click();
    else if (state === "slide-edit") await page.locator('[aria-label^="Current slide"]').click();
  } else if (app === "subject") {
    if (state === "focus") { await page.keyboard.press("Tab"); await page.keyboard.press("Tab"); }
    else if (state === "zoom-open") await page.locator('[aria-label="Zoom level"]').click();
    else if (state === "actions-open") await page.locator('[data-testid="pptx-actions"]').click();
    else if (state === "sidebar-open") await page.locator('[data-testid="pptx-sidebar-toggle"]').click();
    else if (state === "slide-edit") await page.locator('[data-testid="office-page-input"]').click();
    else if (state === "notes" || state === "sorter" || state === "present") {
      await page.locator('[data-testid="pptx-actions"]').click();
      await page.waitForTimeout(150);
      await page.locator(`[data-testid="${state === "notes" ? "pptx-notes-toggle" : state === "sorter" ? "pptx-view-mode-sorter" : "pptx-view-mode-present"}"]`).click();
    }
  }
  await page.waitForTimeout(state === "sidebar-open" ? 1000 : 400);
}

async function capture(page, app, viewport, theme, state) {
  const params = new URLSearchParams({ theme, state });
  await page.goto(`${page.__origin}${page.__prefix}?${params}`, { waitUntil: "networkidle" });
  await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true" && /of \d+/.test(document.body.innerText), { timeout: 20000 });
  await page.waitForTimeout(900);
  await applyState(page, app, state);
  if (app === "subject" && (state === "notes" || state === "sorter" || state === "present")) await page.waitForTimeout(900);
  const geometry = await page.evaluate(CLIP_SCRIPT);
  const metrics = await page.evaluate(METRICS_SCRIPT);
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
  const { chromium } = await loadPlaywright();
  const browser = await chromium.launch();
  const servers = {};
  for (const app of appFilter) servers[app] = await serve(APPS[app].dir);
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
            page.__origin = `http://127.0.0.1:${servers[app].address().port}`;
            page.__prefix = APPS[app].prefix;
            try {
              const entry = await capture(page, app, viewport, theme, state);
              entries.push(entry);
              console.log(`  ${app} ${viewportName} ${theme} ${state} → ${entry.clip.width}x${entry.clip.height}`);
            } catch (error) {
              console.log(`  ${app} ${viewportName} ${theme} ${state} → ERROR ${error.message}`);
              entries.push({ app, state, theme, viewport: viewportName, error: error.message });
            } finally { await context.close(); }
          }
        }
      }
    }
  } finally {
    await browser.close();
    for (const server of Object.values(servers)) server.close();
  }
  const log = { generatedAt: new Date().toISOString(), states: [...new Set(entries.map((e) => e.state))], entries };
  mkdirSync(outDir, { recursive: true });
  writeFileSync(path.join(outDir, "capture-log.json"), `${JSON.stringify(log, null, 2)}\n`);
  console.log(`\n▸ ${entries.length} captures`);
  console.log(`▸ ${path.relative(root, path.join(outDir, "capture-log.json"))}`);
}
main().catch((error) => { console.error(error); process.exit(1); });
