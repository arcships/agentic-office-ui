#!/usr/bin/env node
/** SmartArt recon capture (issue #295). Reference vs subject states and DOM. */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const out = path.join(root, "docs/testing/smartart-study/captures");
const mime = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation", ".woff2": "font/woff2", ".wasm": "application/wasm", ".svg": "image/svg+xml", ".png": "image/png" };
const apps = { reference: { dir: path.join(root, "tools/extend-reference/dist"), prefix: "/route.html?route=pptx-viewer" }, subject: { dir: path.join(root, "tools/vue-reference/dist"), prefix: "/pptx-viewer-study.html" } };
const viewports = ["1440x900", "390x844", "390x844:touch"];
const themes = ["light", "dark"];
const zooms = [50, 100, 200];
const topologies = ["smartart-process.pptx", "smartart-cycle.pptx", "smartart-hierarchy.pptx", "smartart-list.pptx", "smartart-drawing-complete.pptx"];
function parseViewport(s) { const [size, mode] = s.split(":"); const [w, h] = size.split("x").map(Number); return { w, h, touch: mode === "touch", name: s }; }
function serve(dir) { return new Promise((resolve) => { const server = createServer((req, res) => { const url = new URL(req.url ?? "/", "http://127.0.0.1"); const file = path.join(dir, decodeURIComponent(url.pathname)); if (!existsSync(file) || statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; } res.writeHead(200, { "content-type": mime[path.extname(file)] ?? "application/octet-stream" }); createReadStream(file).pipe(res); }); server.listen(0, "127.0.0.1", () => resolve(server)); }); }
async function loadPlaywright() { return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href); }
function inspectScript() {
  const rect = (e) => { const r = e.getBoundingClientRect(); return { x: Math.round(r.x), y: Math.round(r.y), width: Math.round(r.width), height: Math.round(r.height), top: Math.round(r.top), right: Math.round(r.right), bottom: Math.round(r.bottom), left: Math.round(r.left) }; };
  const visible = (e) => { const s = getComputedStyle(e); const r = e.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.01 && r.width > 1 && r.height > 1; };
  const viewer = document.querySelector("[data-slot=component-preview]") ?? document.querySelector("[data-testid=pptx-viewer]");
  const refNodes = [...document.querySelectorAll("[data-rpv-node-id*='smartart']")];
  const subBoxes = [...document.querySelectorAll(".pptx-smartart__box")];
  const subGroup = [...document.querySelectorAll("[data-pptx-node-id]")].find((e) => e.getAttribute("data-pptx-node-id") === "5" && /Plan|设计|Deliver/.test(e.textContent ?? ""));
  const nodes = refNodes.length ? refNodes : subBoxes;
  const smartart = document.querySelector("[data-pptx-smartart]");
  return {
    viewer: viewer ? rect(viewer) : null,
    slide: [...document.querySelectorAll("[data-rpv-slide-wrapper], [data-slide-index]")].filter(visible).slice(0, 3).map(rect),
    nodes: nodes.map((e) => {
      const style = getComputedStyle(e);
      const span = e.querySelector("span");
      const textStyle = span ? getComputedStyle(span) : null;
      return {
        id: e.getAttribute("data-rpv-node-id") ?? e.getAttribute("data-pptx-smartart-node") ?? e.getAttribute("data-pptx-node-id"),
        text: (e.textContent ?? "").trim().slice(0, 60),
        rect: rect(e),
        background: style.backgroundColor,
        color: style.color,
        radius: style.borderRadius,
        border: style.border,
        textAlign: style.textAlign,
        fontSize: style.fontSize,
        fontFamily: style.fontFamily,
        textFontSize: textStyle?.fontSize ?? null,
        textFontFamily: textStyle?.fontFamily ?? null,
        textColor: textStyle?.color ?? null,
        textLineHeight: textStyle?.lineHeight ?? null,
      };
    }),
    smartartStatus: smartart?.getAttribute("data-pptx-smartart") ?? null,
    hasPlan: document.body.innerText.includes("Plan"), hasDesign: document.body.innerText.includes("设计"), hasDeliver: document.body.innerText.includes("Deliver"),
    images: [...document.querySelectorAll("img")].filter(visible).length, svgCount: document.querySelectorAll("svg").length, bodyText: document.body.innerText.slice(0, 1200),
  };
}
async function clickIf(page, selector) { const l = page.locator(selector).first(); if (await l.count()) { await l.click({ force: true }); return true; } return false; }
async function setSubjectZoom(page, zoom) { await page.locator("[data-testid=pptx-zoom-select] [role=combobox]").click(); await page.waitForTimeout(150); await page.getByRole("option", { name: `${zoom}%`, exact: true }).click(); await page.waitForTimeout(500); }
async function capture(page, app, viewport, theme, state, zoom, doc) {
  const params = new URLSearchParams({ theme });
  if (app === "reference") { params.set("zoom", String(zoom)); params.set("height", "708"); params.set("doc", `/fixtures/${doc}`); }
  else { params.set("doc", doc); if (state.startsWith("present")) params.set("state", "present"); }
  await page.goto(`${page.__origin}${page.__prefix}${app === "reference" ? "&" : "?"}${params}`, { waitUntil: "networkidle" });
  await page.waitForTimeout(4500);
  if (app === "subject" && zoom !== 100) await setSubjectZoom(page, zoom);
  await clickIf(page, app === "reference" ? '[aria-label="Next slide"]' : '[data-testid="pptx-next-slide"]');
  await page.waitForTimeout(900);
  if (state.startsWith("thumbnail")) { await clickIf(page, app === "reference" ? '[aria-label="Toggle thumbnails"]' : '[data-testid="pptx-sidebar-toggle"]'); await page.waitForTimeout(900); }
  if (state.startsWith("present") && app === "subject") { await clickIf(page, '[data-testid="pptx-actions"]'); await page.waitForTimeout(200); await clickIf(page, '.pptx-toolbar__menu [role="menuitem"]:has-text("Present"), [role="menuitem"]:has-text("Present")'); await page.waitForTimeout(800); }
  const info = await page.evaluate(inspectScript);
  let aria = ""; try { aria = await page.locator(app === "reference" ? "[data-slot=component-preview]" : "[data-testid=pptx-viewer]").ariaSnapshot(); } catch {}
  const clip = info.viewer ? { x: info.viewer.x, y: info.viewer.y, width: info.viewer.width, height: info.viewer.height } : { x: 0, y: 0, width: viewport.w, height: viewport.h };
  const target = path.join(out, app, `${state}-${zoom}`, viewport.name, `${theme}.png`); mkdirSync(path.dirname(target), { recursive: true });
  await page.screenshot({ path: target, clip });
  return { app, state, zoom, doc, theme, viewport: viewport.name, screenshot: path.relative(root, target), clip, info, aria };
}
async function main() {
  const appFilter = (process.argv.includes("--app") ? process.argv[process.argv.indexOf("--app") + 1] : "reference,subject").split(",").filter(Boolean);
  const { chromium } = await loadPlaywright(); const browser = await chromium.launch(); const servers = {}; for (const app of appFilter) servers[app] = await serve(apps[app].dir); const entries = [];
  try {
    for (const app of appFilter) {
      for (const viewportName of viewports) {
        const viewport = parseViewport(viewportName);
        for (const theme of themes) {
          for (const zoom of zooms) {
            const state = `browse-${zoom}`; const context = await browser.newContext({ viewport: { width: viewport.w, height: viewport.h }, deviceScaleFactor: 2, hasTouch: viewport.touch, colorScheme: theme }); const page = await context.newPage(); page.__origin = `http://127.0.0.1:${servers[app].address().port}`; page.__prefix = apps[app].prefix;
            try { const e = await capture(page, app, viewport, theme, state, zoom, "smartart-process.pptx"); entries.push(e); console.log(`${app} ${state} ${viewportName} ${theme} ${e.info.hasDeliver ? "D" : "-"}${e.info.nodes.length}`); }
            catch (err) { console.log(`${app} ${state} ${viewportName} ${theme} ERROR ${err.message}`); entries.push({ app, state, zoom, theme, viewport: viewportName, error: err.message }); }
            finally { await context.close(); }
          }
          for (const state of ["thumbnail-100"]) {
            const context = await browser.newContext({ viewport: { width: viewport.w, height: viewport.h }, deviceScaleFactor: 2, hasTouch: viewport.touch, colorScheme: theme }); const page = await context.newPage(); page.__origin = `http://127.0.0.1:${servers[app].address().port}`; page.__prefix = apps[app].prefix;
            try { const e = await capture(page, app, viewport, theme, state, 100, "smartart-process.pptx"); entries.push(e); console.log(`${app} ${state} ${viewportName} ${theme}`); }
            catch (err) { console.log(`${app} ${state} ${viewportName} ${theme} ERROR ${err.message}`); entries.push({ app, state, zoom: 100, theme, viewport: viewportName, error: err.message }); }
            finally { await context.close(); }
          }
          if (app === "subject") {
            const state = "present-100"; const context = await browser.newContext({ viewport: { width: viewport.w, height: viewport.h }, deviceScaleFactor: 2, hasTouch: viewport.touch, colorScheme: theme }); const page = await context.newPage(); page.__origin = `http://127.0.0.1:${servers[app].address().port}`; page.__prefix = apps[app].prefix;
            try { const e = await capture(page, app, viewport, theme, state, 100, "smartart-process.pptx"); entries.push(e); console.log(`${app} ${state} ${viewportName} ${theme}`); }
            catch (err) { console.log(`${app} ${state} ${viewportName} ${theme} ERROR ${err.message}`); entries.push({ app, state, zoom: 100, theme, viewport: viewportName, error: err.message }); }
            finally { await context.close(); }
          }
        }
      }
      for (const doc of topologies) {
        const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2, colorScheme: "light" }); const page = await context.newPage(); page.__origin = `http://127.0.0.1:${servers[app].address().port}`; page.__prefix = apps[app].prefix; const state = `topology-${doc.replace("smartart-", "").replace(".pptx", "")}`;
        try { const e = await capture(page, app, { w: 1440, h: 900, name: "1440x900" }, "light", state, 100, doc); entries.push(e); console.log(`${app} ${state} ${e.info.nodes.length} nodes deliver=${e.info.hasDeliver}`); }
        catch (err) { console.log(`${app} ${state} ERROR ${err.message}`); entries.push({ app, state, theme: "light", viewport: "1440x900", error: err.message }); }
        finally { await context.close(); }
      }
    }
  } finally { await browser.close(); for (const s of Object.values(servers)) s.close(); }
  mkdirSync(out, { recursive: true }); writeFileSync(path.join(out, "capture-log.json"), `${JSON.stringify({ generatedAt: new Date().toISOString(), entries }, null, 2)}\n`);
  console.log(`\n▸ ${entries.length} entries`); console.log(`▸ ${path.relative(root, path.join(out, "capture-log.json"))}`);
}
main().catch((e) => { console.error(e); process.exit(1); });
