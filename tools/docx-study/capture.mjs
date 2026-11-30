#!/usr/bin/env node
/** DOCX editor chrome study capture (issue #277). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outDir = path.join(root, "docs/testing/docx-editor-study/captures");
const mime = {
  ".html": "text/html",
  ".js": "text/javascript",
  ".css": "text/css",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".woff2": "font/woff2",
  ".wasm": "application/wasm",
  ".svg": "image/svg+xml",
  ".png": "image/png",
};

const APPS = {
  reference: {
    dir: path.join(root, "tools/extend-reference/dist"),
    prefix: "/docx-editor-study.html",
    label: "reference",
  },
  subject: {
    dir: path.join(root, "tools/vue-reference/dist"),
    prefix: "/docx-editor-study.html",
    label: "subject",
  },
  spec: {
    dir: path.join(root, "tools"),
    prefix: "/docx-study/spec/index.html",
    label: "spec",
  },
};

const ALL_STATES = [
  "default",
  "focus",
  "style-open",
  "style-preview",
  "font-open",
  "size-open",
  "spacing-open",
  "zoom-open",
  "highlight-open",
  "border-open",
  "text-color-open",
  "read-only",
  "comments",
  "tracked",
  "page-setup-dialog",
  "find-open",
];
const REFERENCE_STATES = new Set([
  "default", "focus", "style-open", "style-preview", "font-open", "size-open",
  "spacing-open", "zoom-open", "highlight-open", "border-open", "text-color-open",
  "read-only", "comments", "tracked",
]);
const SUBJECT_STATES = new Set(ALL_STATES);
const SPEC_STATES = new Set(["default", "focus", "read-only"]);
const VIEWPORTS = ["1440x900", "390x844", "390x844:touch"];
const THEMES = ["light", "dark"];

function arg(name, fallback) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : fallback;
}

function parseViewport(spec) {
  const [size, mode] = spec.split(":");
  const [width, height] = size.split("x").map(Number);
  return { width, height, touch: mode === "touch", name: spec };
}

function serve(dir) {
  return new Promise((resolve) => {
    const server = createServer((req, res) => {
      const url = new URL(req.url ?? "/", "http://127.0.0.1");
      const file = path.join(dir, decodeURIComponent(url.pathname));
      if (!existsSync(file) || statSync(file).isDirectory()) {
        res.writeHead(404);
        res.end();
        return;
      }
      res.writeHead(200, { "content-type": mime[path.extname(file)] ?? "application/octet-stream" });
      createReadStream(file).pipe(res);
    });
    server.listen(0, "127.0.0.1", () => resolve(server));
  });
}

async function loadPlaywright() {
  const module = await import(
    pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href
  );
  return module;
}

const CLIP_SCRIPT = () => {
  const visible = (element) => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.display !== "none" && style.visibility !== "hidden" && Number(style.opacity) > 0.01 && rect.width > 1 && rect.height > 1;
  };
  const rect = (element) => {
    const r = element.getBoundingClientRect();
    return { x: r.x, y: r.y, width: r.width, height: r.height, top: r.top, right: r.right, bottom: r.bottom, left: r.left };
  };
  const toolbar = document.querySelector(".docx-toolbar-shell")
    ?? document.querySelector("[data-testid=docx-editor-toolbar]")
    ?? [...document.querySelectorAll(".bg-background")]
      .filter((element) => element.querySelector('[aria-label="Bold"]') && element.querySelector(".min-h-11") && element.querySelector(".min-h-12"))
      .sort((left, right) => left.getBoundingClientRect().height - right.getBoundingClientRect().height)[0];
  const stage = document.querySelector("[data-study-stage]");
  const popups = [
    ...document.querySelectorAll(
      "[data-slot=select-popup], [data-slot=select-content], [data-slot=dropdown-menu-content], [data-slot=popover-popup], [data-slot=paragraph-style-preview-card], .docx-pagesetup, .docx-style-preview, [data-testid=docx-style-preview], [role=dialog], .office-find-bar, [data-testid=docx-page-setup-dialog]",
    ),
  ].filter(visible);
  const popupRects = popups.map(rect);
  const toolbarRect = toolbar ? rect(toolbar) : null;
  const rects = [...(toolbarRect ? [toolbarRect] : []), ...popupRects];
  if (!rects.length && stage) rects.push(rect(stage));
  const left = Math.min(...rects.map((r) => r.left));
  const right = Math.max(...rects.map((r) => r.right));
  const top = Math.min(...rects.map((r) => r.top));
  const bottom = Math.max(...rects.map((r) => r.bottom));
  return {
    stage: stage ? rect(stage) : null,
    toolbar: toolbarRect,
    rows: [...new Set(
      [...document.querySelectorAll("button, select, input, [role=combobox]")]
        .filter(visible)
        .filter((element) => toolbar ? toolbar.contains(element) : true)
        .map((element) => Math.round(rect(element).y)),
    )].sort((a, b) => a - b),
    popups: popupRects,
    union: {
      x: Math.max(0, left - 8),
      y: Math.max(0, top - 8),
      width: Math.min(1440, right + 8) - Math.max(0, left - 8),
      height: Math.min(900, bottom + 8) - Math.max(0, top - 8),
    },
  };
};

const METRICS_SCRIPT = () => {
  const visible = (element) => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.display !== "none" && style.visibility !== "hidden" && Number(style.opacity) > 0.01 && rect.width > 1 && rect.height > 1;
  };
  const rect = (element) => {
    const r = element.getBoundingClientRect();
    return { x: Math.round(r.x), y: Math.round(r.y), width: Math.round(r.width), height: Math.round(r.height), top: Math.round(r.top), right: Math.round(r.right), bottom: Math.round(r.bottom), left: Math.round(r.left) };
  };
  const pick = (element, properties) => Object.fromEntries(properties.map((property) => [property, getComputedStyle(element)[property]]));
  const toolbar = document.querySelector(".docx-toolbar-shell")
    ?? document.querySelector("[data-testid=docx-editor-toolbar]")
    ?? [...document.querySelectorAll(".bg-background")]
      .filter((element) => element.querySelector('[aria-label="Bold"]') && element.querySelector(".min-h-11") && element.querySelector(".min-h-12"))
      .sort((left, right) => left.getBoundingClientRect().height - right.getBoundingClientRect().height)[0];
  const topbar = document.querySelector(".docx-toolbar-topbar")
    ?? (toolbar ? toolbar.querySelector(".min-h-11") : null);
  const format = document.querySelector(".docx-toolbar")
    ?? (toolbar ? toolbar.querySelector(".min-h-12") : null);
  const page = document.querySelector("[data-docx-page-wrapper]");
  const pageLabel = document.querySelector("[data-testid=docx-editor-page-current]") ?? [...document.querySelectorAll("div")].find((element) => /^Page \d+ of /.test(element.textContent?.trim() ?? "") && element.children.length === 0);
  const buttons = [...document.querySelectorAll("button, [role=button], select")].filter(visible).map((element) => ({
    tag: element.tagName,
    label: element.getAttribute("aria-label"),
    testId: element.getAttribute("data-testid"),
    text: (element.textContent ?? "").trim().slice(0, 36),
    disabled: element.disabled === true || element.getAttribute("aria-disabled") === "true",
    pressed: element.getAttribute("aria-pressed") ?? element.getAttribute("data-pressed"),
    rect: rect(element),
    style: pick(element, ["height", "fontSize", "color", "backgroundColor", "boxShadow", "borderRadius"]),
  }));
  const popups = [...document.querySelectorAll(
    "[data-slot=select-popup], [data-slot=select-content], [data-slot=dropdown-menu-content], [data-slot=popover-popup], [data-slot=paragraph-style-preview-card], .docx-pagesetup, .docx-style-preview, [data-testid=docx-style-preview], [role=dialog], .office-find-bar, [data-testid=docx-page-setup-dialog]",
  )].filter(visible).map((element) => ({
    slot: element.getAttribute("data-slot"),
    role: element.getAttribute("role"),
    testId: element.getAttribute("data-testid"),
    text: (element.textContent ?? "").trim().slice(0, 80),
    rect: rect(element),
  }));
  return {
    theme: document.documentElement.dataset.officeTheme ?? (document.documentElement.classList.contains("dark") ? "dark" : "light"),
    stage: document.querySelector("[data-study-stage]") ? rect(document.querySelector("[data-study-stage]")) : null,
    toolbar: toolbar ? rect(toolbar) : null,
    topbar: topbar ? rect(topbar) : null,
    format: format ? rect(format) : null,
    page: page ? rect(page) : null,
    pageLabel: pageLabel ? { text: pageLabel.textContent?.trim(), rect: rect(pageLabel) } : null,
    rows: [...new Set(buttons.filter((button) => toolbar && button.rect.x >= (toolbar ? rect(toolbar).x : 0)).map((button) => button.rect.y))].sort((a, b) => a - b),
    buttons: buttons.filter((button) => toolbar && button.rect.x >= (toolbar ? rect(toolbar).x : 0) && button.rect.right <= (toolbar ? rect(toolbar).right : 9999) && button.rect.bottom <= (toolbar ? rect(toolbar).bottom + 1 : 9999)),
    popups,
    active: buttons.filter((button) => button.pressed === "true" || button.pressed === "").map((button) => button.label ?? button.testId ?? button.text),
  };
};

async function applyState(page, app, state) {
  if (app === "reference") {
    if (state === "focus") {
      await page.locator('[aria-label="Bold"]').focus();
    } else if (state === "style-open" || state === "style-preview") {
      await page.locator('[aria-label="Paragraph style"]').click();
      await page.waitForTimeout(500);
      if (state === "style-preview") {
        const options = page.locator('[data-slot=select-item]');
        if (await options.count()) await options.nth(1).hover();
      }
    } else if (state === "font-open") {
      await page.locator('[aria-label="Font family"]').click();
    } else if (state === "size-open") {
      await page.locator('[aria-label="Font size"]').click();
    } else if (state === "spacing-open") {
      await page.locator('[aria-label="Line spacing"]').click();
    } else if (state === "zoom-open") {
      await page.locator('[aria-label="Zoom level"]').click();
    } else if (state === "highlight-open") {
      await page.locator('[aria-label="Highlight color"]').click();
    } else if (state === "border-open") {
      await page.locator("button").filter({ hasText: "Borders" }).first().click();
    } else if (state === "text-color-open") {
      await page.locator('[aria-label="Text color"]').click();
    } else if (state === "read-only") {
      await page.locator('[aria-label="Switch to read-only"]').click();
    } else if (state === "comments") {
      await page.locator('[aria-label="Show comments"]').click();
    } else if (state === "tracked") {
      await page.locator('[aria-label="Show tracked changes"]').click();
    }
  } else if (app === "subject") {
    if (state === "focus") {
      await page.locator('[data-testid="editor-bold"]').focus();
    } else if (state === "style-open" || state === "style-preview") {
      await page.locator('[aria-label="Paragraph style"]').click();
      await page.waitForTimeout(500);
      if (state === "style-preview") {
        const options = page.locator('[data-slot=select-item]');
        if (await options.count()) await options.nth(1).hover();
      }
    } else if (state === "font-open") {
      await page.locator('[aria-label="Font family"]').click();
    } else if (state === "size-open") {
      await page.locator('[aria-label="Font size"]').click();
    } else if (state === "spacing-open") {
      await page.locator('[aria-label="Line spacing"]').click();
    } else if (state === "zoom-open") {
      await page.locator('[aria-label="Zoom level"]').click();
    } else if (state === "highlight-open") {
      await page.locator('[data-testid="editor-highlight-color"]').click();
    } else if (state === "border-open") {
      await page.locator('[data-testid="editor-borders"]').click();
    } else if (state === "text-color-open") {
      await page.locator('[data-testid="editor-text-color"]').click();
    } else if (state === "comments") {
      await page.locator('[data-testid="editor-toggle-comments"]').click();
    } else if (state === "tracked") {
      await page.locator('[data-testid="editor-toggle-tracked-changes"]').click();
    } else if (state === "page-setup-dialog") {
      await page.locator('[data-testid="editor-page-setup"]').click();
    }
    // find-open is applied by the study route once the page count is ready.
  }
  await page.waitForTimeout(450);
}

async function capture(page, app, viewport, theme, state) {
  const params = new URLSearchParams({ theme, state });
  if (state === "comments" || state === "tracked") params.set("doc", "review");
  const url = `${page.__origin}${page.__prefix}?${params.toString()}`;
  await page.goto(url, { waitUntil: "networkidle" });
  await page.waitForFunction(
    () => {
      const text = document.body.innerText;
      return document.documentElement.dataset.studyReady === "true"
        && /Page \d+ of \d+/.test(text)
        && !/Page \d+ of -/.test(text);
    },
    { timeout: 20000 },
  );
  await page.waitForTimeout(700);
  await applyState(page, app, state);
  const geometry = await page.evaluate(CLIP_SCRIPT);
  const metrics = await page.evaluate(METRICS_SCRIPT);
  const clip = {
    x: Math.round(geometry.union.x),
    y: Math.round(geometry.union.y),
    width: Math.max(1, Math.round(geometry.union.width)),
    height: Math.max(1, Math.round(geometry.union.height)),
  };
  const relative = path.join(app, viewport.name, theme, `${state}.png`);
  const target = path.join(outDir, relative);
  mkdirSync(path.dirname(target), { recursive: true });
  await page.screenshot({ path: target, clip });
  return {
    app, state, theme, viewport: viewport.name, screenshot: path.relative(root, target),
    clip, geometry, metrics,
  };
}

async function main() {
  const appFilter = (arg("--app", "reference,subject") ?? "").split(",").filter(Boolean);
  const stateFilter = new Set((arg("--states", "") ?? "").split(",").filter(Boolean));
  const viewportFilter = new Set((arg("--viewports", VIEWPORTS.join(",")) ?? "").split(",").filter(Boolean));
  const themeFilter = new Set((arg("--themes", THEMES.join(",")) ?? "").split(",").filter(Boolean));
  const { chromium } = await loadPlaywright();
  const browser = await chromium.launch();
  const servers = {};
  for (const app of appFilter) {
    if (!APPS[app]) throw new Error(`unknown app: ${app}`);
    servers[app] = await serve(APPS[app].dir);
  }
  const entries = [];
  try {
    for (const app of appFilter) {
      const appDef = APPS[app];
      const supported = app === "reference" ? REFERENCE_STATES : app === "subject" ? SUBJECT_STATES : SPEC_STATES;
      for (const viewportName of VIEWPORTS) {
        if (!viewportFilter.has(viewportName)) continue;
        const viewport = parseViewport(viewportName);
        for (const theme of THEMES) {
          if (!themeFilter.has(theme)) continue;
          for (const state of ALL_STATES) {
            if (stateFilter.size && !stateFilter.has(state)) continue;
            if (!supported.has(state)) continue;
            const context = await browser.newContext({
              viewport: { width: viewport.width, height: viewport.height },
              deviceScaleFactor: 2,
              hasTouch: viewport.touch,
              isMobile: false,
              colorScheme: theme,
            });
            const page = await context.newPage();
            page.__origin = `http://127.0.0.1:${servers[app].address().port}`;
            page.__prefix = appDef.prefix;
            try {
              const entry = await capture(page, app, viewport, theme, state);
              entries.push(entry);
              console.log(`  ${app} ${viewportName} ${theme} ${state} → ${entry.clip.width}x${entry.clip.height}`);
            } catch (error) {
              console.log(`  ${app} ${viewportName} ${theme} ${state} → ERROR ${error.message}`);
              entries.push({ app, state, theme, viewport: viewportName, error: error.message });
            } finally {
              await context.close();
            }
          }
        }
      }
    }
  } finally {
    await browser.close();
    for (const server of Object.values(servers)) server.close();
  }
  const log = {
    generatedAt: new Date().toISOString(),
    states: [...new Set(entries.map((entry) => entry.state))],
    entries,
  };
  mkdirSync(outDir, { recursive: true });
  writeFileSync(path.join(outDir, "capture-log.json"), `${JSON.stringify(log, null, 2)}\n`);
  console.log(`\n▸ ${entries.length} captures`);
  console.log(`▸ ${path.relative(root, path.join(outDir, "capture-log.json"))}`);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
