#!/usr/bin/env node
/**
 * XLSX editor chrome study capture (issue #269, first slice).
 *
 * Reference: full upstream editor (`tools/extend-reference/xlsx-editor-study.html`).
 * Subject:   production app bar + format row + formula row, chrome only
 *            (`tools/vue-reference/xlsx-editor-study.html`).
 *
 * The clip ends at the formula row; grid and sheet tabs are outside this slice.
 * Popup screenshots are clipped to the viewport, so every finding that talks
 * about a popup size uses `geometry.popups[]` from this log, never `clip`.
 */
import { createReadStream, existsSync, mkdirSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import process from "node:process";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outRoot = path.join(root, "docs/testing/xlsx-editor-study/captures");

const APPS = {
  reference: {
    dir: path.join(root, "tools/extend-reference/dist"),
    prefix: "/xlsx-editor-study.html",
  },
  subject: {
    dir: path.join(root, "tools/vue-reference/dist"),
    prefix: "/xlsx-editor-study.html",
  },
  spec: {
    dir: path.join(root, "tools/xlsx-study/spec"),
    prefix: "/index.html",
    static: true,
  },
};

const ALL_STATES = [
  "default",
  "no-selection",
  "empty-cell",
  "merge-pressed",
  "pivot-fields-pressed",
  "appbar-menu",
  "font-family-open",
  "font-size-open",
  "number-format-open",
  "number-format-custom-open",
  "sheet-select-open",
  "merge-menu-open",
  "border-menu-open",
  "border-color-open",
  "alignment-menu-open",
  "text-color-open",
  "fill-color-open",
  "formula-focus",
  "formula-escape",
  "name-box-focus",
  "read-only",
];

const SUBJECT_NA = new Set(["text-color-open", "fill-color-open", "pivot-fields-pressed"]);
const REFERENCE_NA = new Set(["read-only"]);
const SPEC_STATES = new Set(["default", "no-selection", "empty-cell"]);
const POPUP_SELECTOR = "[data-slot=select-popup], [data-slot=select-content], [data-slot=dropdown-menu-content], [data-slot=dropdown-menu-sub-content], [data-slot=popover-content], [data-slot=popover-popup], .office-menu__content, .xlsx-toolbar__menu";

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

async function selectReferenceCell(page, target) {
  const grid = page.locator(".react-xlsx-viewer").first();
  await grid.waitFor({ state: "visible", timeout: 15_000 });
  const box = await grid.boundingBox();
  if (!box) throw new Error("reference grid has no box");
  // Row header gutter (40) + column A (~70), row 2 centre (58 from grid top).
  await page.mouse.click(box.x + 70, box.y + 58);
  await page.waitForFunction(
    () => document.querySelector('input[placeholder^="Select a cell"]')?.value === "Starting Customers",
    null,
    { timeout: 5_000 },
  );
  if (target === "A1") {
    await page.keyboard.press("ArrowUp");
    await page.waitForFunction(
      () => document.querySelectorAll('.border-t.bg-background input')[0]?.value === "A1",
      null,
      { timeout: 5_000 },
    );
    await page.waitForTimeout(200);
  } else if (target === "B2") {
    await page.keyboard.press("ArrowRight");
    await page.waitForFunction(
      () => document.querySelectorAll('.border-t.bg-background input')[0]?.value === "B2",
      null,
      { timeout: 5_000 },
    );
    await page.waitForTimeout(200);
  } else if (target === "E5") {
    for (let i = 0; i < 3; i += 1) await page.keyboard.press("ArrowDown");
    for (let i = 0; i < 4; i += 1) await page.keyboard.press("ArrowRight");
    await page.waitForFunction(
      () => {
        const inputs = [...document.querySelectorAll('.border-t.bg-background input')];
        return inputs[0]?.value === "E5" && inputs[1]?.value === "";
      },
      null,
      { timeout: 5_000 },
    );
  }
}

async function prepareReference(page, state) {
  if (state === "no-selection" || state === "read-only") return;
  const target = state === "number-format-custom-open"
    ? "B2"
    : state === "empty-cell"
      ? "E5"
      : state === "merge-pressed"
        ? "A1"
        : "A2";
  await selectReferenceCell(page, target);
}

async function clickControl(page, app, state) {
  const byLabel = (label) => page.locator(`[aria-label="${label}"]`).first();

  if (state === "appbar-menu") {
    if (app === "reference") await byLabel("Open workbook actions").click();
    else await page.locator('[data-testid="xlsx-toolbar-actions"]').click();
    return;
  }
  if (state === "pivot-fields-pressed") {
    await byLabel("Pivot fields").click();
    await page.waitForTimeout(300);
    return;
  }
  if (state === "font-family-open") return byLabel("Font family").click();
  if (state === "font-size-open") return byLabel("Font size").click();
  if (state === "number-format-open" || state === "number-format-custom-open") {
    return byLabel("Number format").click();
  }
  if (state === "sheet-select-open") return byLabel("Active sheet").click();
  if (state === "merge-menu-open") return byLabel("Merge cells options").click();
  if (state === "alignment-menu-open") {
    if (app === "reference") await byLabel("More alignment").click();
    else await page.locator('[data-testid="xlsx-ribbon-more-alignment"]').click();
    return;
  }
  if (state === "border-menu-open") return byLabel("Cell borders").click();
  if (state === "border-color-open") {
    await byLabel("Cell borders").click();
    await page.waitForTimeout(150);
    await page.locator('[data-slot="dropdown-menu-sub-trigger"], .office-menu__sub-trigger').last().click();
    await page.waitForTimeout(400);
    return;
  }
  if (state === "text-color-open") {
    if (app === "reference") return byLabel("Text color").click();
    return;
  }
  if (state === "fill-color-open") {
    if (app === "reference") return byLabel("Fill color").click();
    return;
  }
  if (state === "formula-focus" || state === "formula-escape") {
    const input = page.locator('input[placeholder^="Select a cell"]').first();
    await input.click();
    if (state === "formula-escape") {
      await input.fill("=SUM(B2:B3)");
      await page.keyboard.press("Escape");
      await page.waitForTimeout(200);
    }
    return;
  }
  if (state === "name-box-focus") {
    if (app === "reference") {
      await page.locator('.border-t.bg-background input').first().focus();
    } else {
      await page.locator('[data-testid="xlsx-name-box"]').focus();
    }
  }
}

const CLIP_SCRIPT = `(({ app }) => {
  const stage = document.querySelector("[data-study-stage]");
  const popupSelector = ${JSON.stringify(POPUP_SELECTOR)};
  const popups = [...document.querySelectorAll(popupSelector)].filter((el) => {
    const r = el.getBoundingClientRect();
    return r.width > 0 || r.height > 0;
  });
  const formula =
    app === "reference"
      ? (() => {
          const input = document.querySelector('input[placeholder^="Select a cell"]');
          return input?.closest(".border-t.bg-background.px-2.py-1") ?? input?.parentElement?.parentElement ?? null;
        })()
      : document.querySelector(".xlsx-formula-bar") ?? document.querySelector("[data-formula-row]");
  const rect = (el) => {
    if (!el) return null;
    const r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) return null;
    return { x: r.x, y: r.y, width: r.width, height: r.height };
  };
  return { stage: rect(stage), formula: rect(formula), popup: rect(popups[0] ?? null), popups: popups.map(rect).filter(Boolean) };
})`;

const METRICS_SCRIPT = `(({ app, popupSelector }) => {
  const pick = (el, keys) => {
    if (!el) return null;
    const s = getComputedStyle(el);
    const r = el.getBoundingClientRect();
    return {
      rect: { x: r.x, y: r.y, width: r.width, height: r.height },
      ...Object.fromEntries(keys.map((key) => [key, s[key]])),
    };
  };
  const visiblePopups = [...document.querySelectorAll(popupSelector)].filter((el) => {
    const r = el.getBoundingClientRect();
    return r.width > 0 || r.height > 0;
  });
  const appbar = document.querySelector(".min-h-11") ?? document.querySelector('[data-testid="xlsx-toolbar"]') ?? document.querySelector("[data-appbar]");
  const format = app === "reference"
    ? document.querySelector(".min-h-12")
    : document.querySelector('[data-testid="xlsx-format-toolbar"]') ?? document.querySelector("[data-format-row]");
  const formula = app === "reference"
    ? (() => { const input = document.querySelector('input[placeholder^="Select a cell"]'); return input?.closest(".border-t.bg-background.px-2.py-1") ?? null; })()
    : document.querySelector(".xlsx-formula-bar") ?? document.querySelector("[data-formula-row]");
  const controls = [...document.querySelectorAll("button, [role=combobox], input, select")]
    .filter((el) => el.getBoundingClientRect().width > 0);
  const nameBox = app === "reference"
    ? document.querySelector('.border-t.bg-background input')
    : document.querySelector('[data-testid="xlsx-name-box"]');
  const formulaInput = app === "reference"
    ? document.querySelector('input[placeholder^="Select a cell"]')
    : document.querySelector('[data-testid="xlsx-formula-input"]');
  const formulaGroup = formula?.querySelector(".xlsx-formula-bar__group, [data-slot=group]") ?? formula?.firstElementChild ?? null;
  const sheetTrigger = document.querySelector('[aria-label="Active sheet"]');
  const itemSelector = '[role="menuitem"], [role="menuitemcheckbox"], [role="option"], [data-slot="dropdown-menu-item"], .office-menu__item, [data-slot="select-item"]';
  const menuItems = (() => {
    const seen = new Set();
    return visiblePopups.flatMap((popup) => [...popup.querySelectorAll(itemSelector)])
      .filter((el) => {
        if (seen.has(el)) return false;
        seen.add(el);
        const r = el.getBoundingClientRect();
        return r.width > 0 || r.height > 0;
      })
      .map((el) => ({
        text: el.textContent?.trim().slice(0, 60) ?? "",
        height: el.getBoundingClientRect().height,
        icons: el.querySelectorAll("svg").length,
        fontSize: getComputedStyle(el).fontSize,
      }));
  })();
  return {
    appbar: pick(appbar, ["height", "paddingTop", "paddingBottom", "paddingLeft", "paddingRight", "borderBottomWidth", "backgroundColor"]),
    format: pick(format, ["height", "paddingTop", "paddingBottom", "paddingLeft", "paddingRight", "borderBottomWidth", "backgroundColor"]),
    formula: pick(formula, ["height", "paddingTop", "paddingBottom", "paddingLeft", "paddingRight", "borderTopWidth", "borderBottomWidth", "backgroundColor"]),
    formulaGroup: pick(formulaGroup, ["height", "borderTopWidth", "borderBottomWidth", "paddingTop", "paddingBottom", "boxSizing"]),
    sheetTrigger: pick(sheetTrigger, ["height", "width", "borderTopWidth", "backgroundColor"]),
    activeToggles: controls.filter((el) => el.hasAttribute("data-pressed") || el.getAttribute("aria-pressed") === "true" || el.getAttribute("data-state") === "on").map((el) => el.getAttribute("aria-label")),
    disabledControls: controls.filter((el) => el.matches(":disabled") || el.getAttribute("aria-disabled") === "true").length,
    controlCount: controls.length,
    nameBox: nameBox ? {
      value: nameBox.value ?? "",
      readOnly: Boolean(nameBox.readOnly),
      disabled: Boolean(nameBox.disabled),
      role: nameBox.getAttribute("role"),
      ariaAutocomplete: nameBox.getAttribute("aria-autocomplete"),
    } : null,
    formulaInput: formulaInput ? {
      value: formulaInput.value ?? "",
      placeholder: formulaInput.placeholder ?? "",
      disabled: Boolean(formulaInput.disabled),
    } : null,
    menuItems,
    popups: visiblePopups.map((el) => pick(el, ["backgroundColor", "borderTopWidth", "borderRadius", "boxShadow", "maxHeight", "overflowY"])),
    popup: pick(visiblePopups[0] ?? null, ["backgroundColor", "borderTopWidth", "borderRadius", "boxShadow", "maxHeight", "overflowY"]),
    bodyText: document.querySelector("[data-study-stage]")?.innerText.slice(0, 500) ?? "",
  };
})`;

function rectUnion(rects) {
  const valid = rects.filter(Boolean);
  const left = Math.min(...valid.map((rect) => rect.x));
  const top = Math.min(...valid.map((rect) => rect.y));
  const right = Math.max(...valid.map((rect) => rect.x + rect.width));
  const bottom = Math.max(...valid.map((rect) => rect.y + rect.height));
  return { left, top, right, bottom };
}

async function capture(page, app, folder, theme, state, log) {
  await page.locator("[data-study-stage]").first().waitFor({ state: "visible", timeout: 15_000 });
  await page.evaluate(() => document.fonts.ready);
  await page.addStyleTag({
    content: `*,*::before,*::after{animation-duration:0s!important;animation-delay:0s!important;transition:none!important;caret-color:transparent!important}`,
  });

  if (app === "reference") await prepareReference(page, state);
  if (app !== "spec") await clickControl(page, app, state);
  await page.waitForTimeout(500);

  const geometry = await page.evaluate(
    ({ script, app }) => new Function(`return (${script})`)()({ app }),
    { script: CLIP_SCRIPT, app },
  );
  if (process.env.XLSX_STUDY_DEBUG) {
    console.log("    debug", await page.evaluate((popupSelector) => ({
      expanded: document.querySelector('[aria-label="Font family"]')?.getAttribute('aria-expanded'),
      popups: [...document.querySelectorAll(popupSelector)].map((el) => {
        const r = el.getBoundingClientRect();
        return { cls: el.className, w: r.width, h: r.height, display: getComputedStyle(el).display };
      }),
    }), POPUP_SELECTOR));
  }

  const viewportSize = page.viewportSize();
  const popupRects = geometry.popups ?? [];
  const chromeBottom = Math.max(
    geometry.formula ? geometry.formula.y + geometry.formula.height : 0,
    ...popupRects.map((rect) => rect.y + rect.height),
  );
  const chromeRight = Math.max(
    geometry.stage.x + geometry.stage.width,
    ...popupRects.map((rect) => rect.x + rect.width),
  );
  const union = {
    left: geometry.stage.x,
    top: geometry.stage.y,
    right: chromeRight,
    bottom: chromeBottom,
  };
  const padding = popupRects.length ? 8 : 0;
  const clip = {
    x: Math.max(0, union.left - padding),
    y: Math.max(0, union.top - padding),
    width: Math.min(viewportSize.width, union.right + padding) - Math.max(0, union.left - padding),
    height: Math.min(viewportSize.height, union.bottom + padding) - Math.max(0, union.top - padding),
  };

  const destination = path.join(outRoot, app, folder, theme, `${state}.png`);
  mkdirSync(path.dirname(destination), { recursive: true });
  await page.screenshot({ path: destination, clip, animations: "disabled" });

  const metrics = await page.evaluate(
    ({ script, app, popupSelector }) => new Function(`return (${script})`)()({ app, popupSelector }),
    { script: METRICS_SCRIPT, app, popupSelector: POPUP_SELECTOR },
  );
  delete metrics.bodyText;

  log.push({
    app,
    viewport: folder,
    theme,
    state,
    clip,
    geometry,
    metrics,
    screenshot: path.relative(root, destination),
  });
  console.log(`  ${app} ${folder} ${theme} ${state} → ${clip.width.toFixed(0)}x${clip.height.toFixed(0)}`);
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
            if (app === "subject" && SUBJECT_NA.has(state)) {
              console.log(`  subject ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            if (app === "reference" && REFERENCE_NA.has(state)) {
              console.log(`  reference ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            if (app === "spec" && !SPEC_STATES.has(state)) {
              console.log(`  spec ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            const params = new URLSearchParams({ state, theme });
            for (let attempt = 1; attempt <= 2; attempt += 1) {
              try {
                await page.goto(`${servers[app].url}${APPS[app].prefix}?${params}`, {
                  waitUntil: "networkidle",
                });
                await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true");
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
