#!/usr/bin/env node
/**
 * XLSX sheet-tabs study capture (issue #273).
 *
 * Reference: full upstream editor (`tools/extend-reference/xlsx-tabs-study.html`)
 * with WorkbookSheetTabs + Base UI Tabs/ScrollArea.
 * Subject: production `XlsxSheetTabs` driven by a tabs-only controller.
 * Spec: simplified renderable strip.
 */
import { createReadStream, existsSync, mkdirSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import process from "node:process";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outRoot = path.join(root, "docs/testing/xlsx-tabs-study/captures");

const APPS = {
  reference: {
    dir: path.join(root, "tools/extend-reference/dist"),
    prefix: "/xlsx-tabs-study.html",
  },
  subject: {
    dir: path.join(root, "tools/vue-reference/dist"),
    prefix: "/xlsx-tabs-study.html",
  },
  spec: {
    dir: path.join(root, "tools"),
    prefix: "/tabs-study/spec/index.html",
    static: true,
  },
};

const ALL_STATES = [
  "default",
  "active",
  "active-end",
  "hover",
  "preview",
  "focus",
  "overflow",
  "scrolled",
  "drag",
  "actions",
  "hidden",
  "single-sheet",
  "context-menu",
  "read-only",
];

const REFERENCE_NA = new Set(["drag", "actions", "hidden", "single-sheet", "context-menu", "read-only"]);
const SUBJECT_NA = new Set(["single-sheet"]);
const SPEC_STATES = new Set(["default", "active", "hover", "focus", "overflow", "scrolled"]);

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".woff2": "font/woff2",
  ".woff": "font/woff",
  ".wasm": "application/wasm",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
};

function parseArg(name, fallback) {
  const index = process.argv.indexOf(name);
  if (index === -1) return fallback;
  return process.argv[index + 1] ?? fallback;
}

const states = parseArg("--states", ALL_STATES.join(",")).split(",").map((value) => value.trim());
const themes = parseArg("--themes", "light,dark").split(",").map((value) => value.trim());
const viewports = parseArg("--viewports", "1440x900,390x844,390x844:touch")
  .split(",")
  .map((value) => value.trim());
const apps = parseArg("--app", "reference,subject").split(",").map((value) => value.trim());

function serve(directory) {
  const server = createServer((request, response) => {
    const url = new URL(request.url, "http://127.0.0.1");
    let file = path.join(directory, decodeURIComponent(url.pathname));
    if (url.pathname === "/") file = path.join(directory, "index.html");
    if (!file.startsWith(directory) || !existsSync(file) || statSync(file).isDirectory()) {
      response.writeHead(404);
      response.end("not found");
      return;
    }
    response.writeHead(200, {
      "content-type": MIME[path.extname(file)] ?? "application/octet-stream",
      "cache-control": "no-store",
    });
    createReadStream(file).pipe(response);
  });
  return new Promise((resolve) => {
    server.listen(0, "127.0.0.1", () => {
      resolve({ server, url: `http://127.0.0.1:${server.address().port}` });
    });
  });
}

async function loadPlaywright() {
  const candidate =
    process.env.PLAYWRIGHT_MODULE ??
    path.join(process.env.HOME ?? "", ".local/share/mise/installs/playwright/latest/node_modules/playwright");
  const module = await import(pathToFileURL(path.join(candidate, "index.mjs")).href);
  return module;
}

function tabLocator(page, index = 1) {
  return page.locator("[role=tab]").nth(index);
}

async function scrollStrip(page, app, waitMs) {
  await page.evaluate(({ app }) => {
    const scroll = app === "reference"
      ? document.querySelector("[data-slot=scroll-area-viewport]")
      : app === "subject"
        ? document.querySelector(".xlsx-sheettabs__scroll")
        : null;
    if (scroll) {
      scroll.scrollLeft = scroll.scrollWidth;
      scroll.dispatchEvent(new Event("scroll", { bubbles: true }));
    }
  }, { app });
  await page.waitForTimeout(waitMs);
}

async function scrollStripToEnd(page, app) {
  await scrollStrip(page, app, 500);
}

async function dragFirstTab(page) {
  await page.evaluate(() => {
    const source = document.querySelector('[role=tab]')?.parentElement;
    const target = document.querySelectorAll('[role=tab]')[1]?.parentElement;
    if (!source || !target) throw new Error("tabs missing for drag");
    const dataTransfer = new DataTransfer();
    source.dispatchEvent(new DragEvent("dragstart", { bubbles: true, cancelable: true, dataTransfer }));
    const rect = target.getBoundingClientRect();
    target.dispatchEvent(new DragEvent("dragover", {
      bubbles: true,
      cancelable: true,
      clientX: rect.left + rect.width * 0.9,
      dataTransfer,
    }));
  });
  await page.waitForTimeout(200);
}

async function openTabMenu(page) {
  const tab = page.locator('[role=tab][aria-selected="false"]').first();
  await tab.click({ button: "right" });
  await page.waitForTimeout(200);
}

async function ensureStripVisible(page, app) {
  await page.evaluate(({ app }) => {
    const list = document.querySelector("[role=tablist]");
    let strip = null;
    if (app === "reference") {
      let node = list;
      while (node && !String(node.className || "").includes("bg-muted/40")) node = node.parentElement;
      strip = node;
    } else if (app === "subject") {
      strip = document.querySelector("[data-testid=xlsx-sheet-tabs]");
    } else {
      strip = document.querySelector("[data-spec-strip]");
    }
    strip?.scrollIntoView?.({ block: "center", inline: "nearest" });
  }, { app });
  await page.waitForTimeout(120);
}

async function applyState(page, app, state) {
  if (app === "spec") return;
  if (state === "active") {
    await tabLocator(page, 1).click();
    await page.mouse.move(5, 5);
    await page.waitForTimeout(150);
    return;
  }
  if (state === "active-end") {
    await tabLocator(page, await page.locator("[role=tab]").count() - 1).click();
    await page.mouse.move(5, 5);
    await page.waitForTimeout(250);
    return;
  }
  if (state === "hover") {
    await tabLocator(page, 1).hover();
    await page.waitForTimeout(120);
    return;
  }
  if (state === "preview") {
    await tabLocator(page, 1).hover();
    await page.waitForTimeout(850);
    return;
  }
  if (state === "focus") {
    await tabLocator(page, 1).focus();
    await page.waitForTimeout(150);
    return;
  }
  if (state === "scrolled") {
    await scrollStripToEnd(page, app);
    return;
  }
  if (state === "drag") {
    await dragFirstTab(page);
    return;
  }
  if (state === "context-menu") {
    await openTabMenu(page);
  }
}

const CLIP_SCRIPT = `(({ app }) => {
  const rect = (el) => {
    if (!el) return null;
    const r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) return null;
    return { x: r.x, y: r.y, width: r.width, height: r.height };
  };
  const list = document.querySelector("[role=tablist]");
  let strip = null;
  if (app === "reference") {
    let node = list;
    while (node && !String(node.className || "").includes("bg-muted/40")) node = node.parentElement;
    strip = node;
  } else if (app === "subject") {
    strip = document.querySelector("[data-testid=xlsx-sheet-tabs]");
  } else {
    strip = document.querySelector("[data-spec-strip]");
  }
  const preview = [...document.querySelectorAll("img")].find((img) => img.alt?.endsWith("preview"))?.closest("div[style]")
    ?? document.querySelector(".xlsx-sheettabs__thumbnail");
  const menu = document.querySelector("[data-testid=xlsx-sheet-tab-menu]");
  return { stage: rect(document.querySelector("[data-study-stage]")), strip: rect(strip), list: rect(list), preview: rect(preview), menu: rect(menu), scroll: { x: window.scrollX, y: window.scrollY } };
})`;

const METRICS_SCRIPT = `(({ app }) => {
  const pick = (el, keys) => {
    if (!el) return null;
    const s = getComputedStyle(el);
    const r = el.getBoundingClientRect();
    return {
      rect: { x: r.x, y: r.y, width: r.width, height: r.height },
      ...Object.fromEntries(keys.map((key) => [key, s[key]])),
    };
  };
  const list = document.querySelector("[role=tablist]");
  let strip = null;
  if (app === "reference") {
    let node = list;
    while (node && !String(node.className || "").includes("bg-muted/40")) node = node.parentElement;
    strip = node;
  } else if (app === "subject") {
    strip = document.querySelector("[data-testid=xlsx-sheet-tabs]");
  } else {
    strip = document.querySelector("[data-spec-strip]");
  }
  const scroll = list?.parentElement?.parentElement?.getAttribute("data-slot") === "scroll-area"
    ? list.parentElement.parentElement
    : [...(strip?.querySelectorAll("*") ?? [])].find((el) => el.getAttribute("data-slot") === "scroll-area-viewport" || String(el.className).includes("xlsx-sheettabs__scroll"));
  const viewport = app === "reference"
    ? [...(strip?.querySelectorAll("*") ?? [])].find((el) => el.getAttribute("data-slot") === "scroll-area-viewport")
    : app === "subject"
      ? strip?.querySelector(".xlsx-sheettabs__scroll")
      : strip?.querySelector("[data-spec-viewport]");
  const tabs = [...document.querySelectorAll("[role=tab]")].map((tab) => ({
    text: tab.textContent?.trim() ?? "",
    selected: tab.getAttribute("aria-selected"),
    tabindex: tab.getAttribute("tabindex"),
    rect: tab.getBoundingClientRect().toJSON(),
    className: tab.className,
    style: {
      color: getComputedStyle(tab).color,
      backgroundColor: getComputedStyle(tab).backgroundColor,
      boxShadow: getComputedStyle(tab).boxShadow,
      fontSize: getComputedStyle(tab).fontSize,
      fontWeight: getComputedStyle(tab).fontWeight,
      borderRadius: getComputedStyle(tab).borderRadius,
    },
  }));
  const previewImg = [...document.querySelectorAll("img")].find((img) => img.alt?.endsWith("preview"));
  const preview = previewImg?.closest("div[style]") ?? document.querySelector(".xlsx-sheettabs__thumbnail");
  const previewCanvas = preview?.querySelector("canvas") ?? null;
  const menu = document.querySelector("[data-testid=xlsx-sheet-tab-menu]");
  const indicator = document.querySelector("[data-testid=xlsx-sheet-drop-indicator]");
  const dragging = document.querySelector('[data-dragging="true"]');
  const viewportMetrics = viewport ? {
    ...pick(viewport, ["height", "paddingBottom", "overflowX", "overflowY"]),
    scrollWidth: viewport.scrollWidth,
    clientWidth: viewport.clientWidth,
    scrollLeft: viewport.scrollLeft,
  } : null;
  return {
    strip: pick(strip, ["height", "paddingTop", "paddingBottom", "paddingLeft", "paddingRight", "backgroundColor", "borderTopWidth"]),
    list: pick(list, ["height", "gap", "padding", "borderRadius", "backgroundColor", "color", "fontSize"]),
    viewport: viewportMetrics,
    tabs,
    preview: preview ? { rect: preview.getBoundingClientRect().toJSON(), img: previewImg ? { alt: previewImg.alt, naturalWidth: previewImg.naturalWidth, naturalHeight: previewImg.naturalHeight } : null, canvas: previewCanvas ? { width: previewCanvas.width, height: previewCanvas.height } : null } : null,
    menu: menu ? { rect: menu.getBoundingClientRect().toJSON(), items: [...menu.querySelectorAll('[role=menuitem]')].map((item) => ({ text: item.textContent?.trim() ?? "", disabled: item.disabled === true, testId: item.getAttribute("data-testid") })) } : null,
    indicator: indicator ? indicator.getBoundingClientRect().toJSON() : null,
    dragging: Boolean(dragging),
    actions: strip ? [...strip.querySelectorAll("[data-testid=xlsx-add-sheet], [data-testid=xlsx-remove-sheet], .xlsx-sheettabs__nav-btn")].map((el) => ({ testId: el.getAttribute("data-testid"), label: el.getAttribute("aria-label"), disabled: el.disabled === true, rect: el.getBoundingClientRect().toJSON() })) : [],
    overflow: viewport ? viewport.scrollWidth > viewport.clientWidth + 1 : false,
  };
})`;

async function capture(page, app, folder, theme, state, log) {
  await page.locator("[data-study-stage]").waitFor({ state: "visible", timeout: 20_000 });
  await page.evaluate(() => document.fonts.ready);
  await page.addStyleTag({
    content: `*,*::before,*::after{animation-duration:0s!important;animation-delay:0s!important;transition:none!important;caret-color:transparent!important}`,
  });
  await page.waitForTimeout(300);
  await ensureStripVisible(page, app);
  await applyState(page, app, state);
  const geometry = await page.evaluate(
    ({ script, app }) => new Function(`return (${script})`)()({ app }),
    { script: CLIP_SCRIPT, app },
  );
  const boxes = [geometry.strip, geometry.preview, geometry.menu].filter(Boolean);
  const left = Math.min(...boxes.map((box) => box.x));
  const top = Math.min(...boxes.map((box) => box.y));
  const right = Math.max(...boxes.map((box) => box.x + box.width));
  const bottom = Math.max(...boxes.map((box) => box.y + box.height));
  const viewport = page.viewportSize();
  const scroll = geometry.scroll ?? { x: 0, y: 0 };
  const clip = {
    x: Math.max(0, Math.floor(left + scroll.x)),
    y: Math.max(0, Math.floor(top + scroll.y)),
    width: Math.ceil(right) - Math.floor(left),
    height: Math.ceil(bottom) - Math.floor(top),
  };
  const destination = path.join(outRoot, app, folder, theme, `${state}.png`);
  mkdirSync(path.dirname(destination), { recursive: true });
  await page.screenshot({ path: destination, clip, animations: "disabled" });
  const metrics = await page.evaluate(
    ({ script, app }) => new Function(`return (${script})`)()({ app }),
    { script: METRICS_SCRIPT, app },
  );
  log.push({ app, viewport: folder, theme, state, clip, geometry, metrics, screenshot: path.relative(root, destination) });
  console.log(`  ${app} ${folder} ${theme} ${state} → ${clip.width}x${clip.height}`);
}

async function main() {
  const { chromium } = await loadPlaywright();
  const servers = {};
  for (const app of apps) {
    if (!existsSync(APPS[app].dir)) throw new Error(`${app} dist missing`);
    servers[app] = await serve(APPS[app].dir);
  }
  const browser = await chromium.launch({ headless: true });
  const log = [];
  try {
    for (const app of apps) {
      for (const viewport of viewports) {
        const touch = viewport.endsWith(":touch");
        const [width, height] = (touch ? viewport.slice(0, -6) : viewport).split("x").map(Number);
        const folder = touch ? `${viewport.slice(0, -6)}-touch` : viewport;
        for (const theme of themes) {
          const context = await browser.newContext({
            viewport: { width, height },
            deviceScaleFactor: 2,
            colorScheme: theme,
            reducedMotion: "reduce",
            hasTouch: touch,
            isMobile: touch,
          });
          const page = await context.newPage();
          for (const state of states) {
            if (app === "reference" && REFERENCE_NA.has(state)) {
              console.log(`  reference ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            if (app === "subject" && SUBJECT_NA.has(state)) {
              console.log(`  subject ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            if (app === "spec" && !SPEC_STATES.has(state)) {
              console.log(`  spec ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            const overflow = ["overflow", "scrolled", "active-end", "drag"].includes(state);
            const params = new URLSearchParams({ state, theme });
            if (app === "reference" && overflow) params.set("doc", "overflow");
            for (let attempt = 1; attempt <= 2; attempt += 1) {
              try {
                await page.goto(`${servers[app].url}${APPS[app].prefix}?${params}`, { waitUntil: "networkidle" });
                await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true");
                await page.waitForTimeout(600);
                await capture(page, app, folder, theme, state, log);
                break;
              } catch (error) {
                if (attempt === 2) throw error;
                console.warn(`  retry ${app} ${folder} ${theme} ${state}: ${error.message.split("\n")[0]}`);
              }
            }
            await page.goto("about:blank");
          }
          await context.close();
        }
      }
    }
  } finally {
    await browser.close();
    for (const { server } of Object.values(servers)) server.close();
  }
  mkdirSync(outRoot, { recursive: true });
  const logPath = path.join(outRoot, "capture-log.json");
  writeFileSync(logPath, `${JSON.stringify({ generatedAt: new Date().toISOString(), states, themes, viewports, entries: log }, null, 2)}\n`);
  console.log(`\n▸ ${log.length} captures`);
  console.log(`▸ ${path.relative(root, logPath)}`);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
