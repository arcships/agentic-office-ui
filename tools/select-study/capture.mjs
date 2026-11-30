#!/usr/bin/env node
/**
 * Select study capture (issue #265).
 *
 * Serves the built harness apps, drives Chromium at DPR 2, prepares each
 * discovered Select state, and writes:
 *
 *   captures/reference/<viewport>/<theme>/<state>.png
 *   captures/subject/<viewport>/<theme>/<state>.png
 *   captures/capture-log.json
 *
 * The log carries the runtime evidence for the state graph: which item is
 * highlighted/selected, popup side/align, key rects and computed styles.
 *
 * Usage:
 *   node tools/select-study/capture.mjs [--states open,highlighted] \
 *     [--themes light,dark] [--viewports 1440x900,390x844] [--app reference|subject]
 */
import { createReadStream, existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import process from "node:process";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outRoot = path.join(root, "docs/testing/select-study/captures");

const APPS = {
  reference: {
    dir: path.join(root, "tools/extend-reference/dist"),
    prefix: "/select-study.html",
    openStates: new Set([
      "open",
      "highlighted",
      "checked",
      "disabled-item",
      "scroll",
      "scroll-bottom",
      "grouped",
      "item-aligned",
      "popper",
      "placeholder-open",
    ]),
  },
  subject: {
    dir: path.join(root, "tools/vue-reference/dist"),
    prefix: "/select-study.html",
    openStates: new Set([
      "open",
      "highlighted",
      "checked",
      "disabled-item",
      "scroll",
      "scroll-bottom",
      "grouped",
      "item-aligned",
      "popper",
      "placeholder-open",
    ]),
  },
  spec: {
    dir: root,
    prefix: "/tools/select-study/spec/index.html",
    static: true,
    openStates: new Set(),
  },
};

const ALL_STATES = [
  "trigger-default",
  "trigger-hover",
  "trigger-pressed",
  "trigger-focus",
  "trigger-disabled",
  "trigger-invalid",
  "trigger-placeholder",
  "trigger-sm",
  "trigger-lg",
  "open",
  "highlighted",
  "checked",
  "disabled-item",
  "scroll",
  "scroll-bottom",
  "keyboard",
  "typeahead",
  "grouped",
  "item-aligned",
  "popper",
  "placeholder-open",
  "select-button",
];

const SUBJECT_NA = new Set(["select-button", "item-aligned"]);
const SPEC_NA = new Set(["item-aligned"]);

function parseArg(name, fallback) {
  const index = process.argv.indexOf(name);
  if (index === -1) return fallback;
  return process.argv[index + 1] ?? fallback;
}

const states = parseArg("--states", ALL_STATES.join(",")).split(",").map((value) => value.trim());
const themes = parseArg("--themes", "light,dark").split(",").map((value) => value.trim());
const viewports = parseArg("--viewports", "1440x900,390x844")
  .split(",")
  .map((value) => value.trim());
const apps = parseArg("--app", "reference,subject").split(",").map((value) => value.trim());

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
};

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
  const candidates = [
    process.env.PLAYWRIGHT_MODULE,
    path.join(process.env.HOME ?? "", ".local/share/mise/installs/playwright/latest/node_modules/playwright"),
  ].filter(Boolean);
  for (const candidate of candidates) {
    if (!existsSync(candidate)) continue;
    const module = await import(pathToFileURL(path.join(candidate, "index.mjs")).href);
    return module;
  }
  throw new Error("Playwright not found; set PLAYWRIGHT_MODULE to the package directory");
}

const ACTION_TIMEOUT = 15_000;

async function openSubjectSelect(page) {
  const trigger = page.locator("[data-slot=select-trigger]").first();
  await trigger.click();
  await page.waitForSelector('[role="listbox"]', { timeout: ACTION_TIMEOUT });
}

async function prepare(page, app, state) {
  if (APPS[app].static) return;
  const trigger = page.locator("[data-slot=select-trigger]").first();
  const isReference = app === "reference";

  if (state === "trigger-hover") {
    await trigger.hover();
    await page.waitForTimeout(120);
    return;
  }
  if (state === "trigger-pressed") {
    const box = await trigger.boundingBox();
    if (!box) throw new Error("trigger has no box");
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.waitForTimeout(700);
    return;
  }
  if (state === "trigger-focus") {
    await trigger.focus();
    await page.waitForTimeout(120);
    return;
  }
  if (state === "select-button") {
    return;
  }

  const needsOpen = APPS[app].openStates.has(state);
  if (needsOpen && !isReference) {
    await openSubjectSelect(page);
  }
  if (needsOpen && isReference) {
    await page.waitForSelector('[role="listbox"]', { timeout: ACTION_TIMEOUT });
  }

  if (state === "highlighted") {
    await page.locator("[data-slot=select-item]").nth(2).hover();
    await page.waitForTimeout(120);
    return;
  }
  if (state === "checked") {
    // Move the highlight to another row, then leave the list so the selected
    // row keeps only its check indicator.
    await page.locator("[data-slot=select-item]").nth(2).hover();
    await page.mouse.move(4, 4);
    await page.waitForTimeout(160);
    return;
  }
  if (state === "disabled-item") {
    const items = page.locator("[data-slot=select-item]");
    const box = await items.nth((await items.count()) - 1).boundingBox();
    if (box) await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.waitForTimeout(120);
    return;
  }
  if (state === "scroll" || state === "scroll-bottom") {
    const viewportSelector = isReference ? "[data-slot=select-list]" : ".office-select__viewport";
    await page.evaluate(
      ({ selector, bottom }) => {
        const scroller = document.querySelector(selector);
        if (!scroller) throw new Error(`no scroller ${selector}`);
        const max = scroller.scrollHeight - scroller.clientHeight;
        scroller.scrollTop = bottom ? max : Math.round(max * 0.45);
        scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
      },
      { selector: viewportSelector, bottom: state === "scroll-bottom" },
    );
    await page.waitForTimeout(250);
    return;
  }
  if (state === "keyboard" || state === "typeahead") {
    await trigger.focus();
    await page.keyboard.press("Enter");
    await page.waitForSelector('[role="listbox"]', { timeout: ACTION_TIMEOUT });
    await page.waitForTimeout(80);
    if (state === "keyboard") {
      await page.keyboard.press("ArrowDown");
      await page.keyboard.press("ArrowDown");
    } else {
      await page.keyboard.type("p");
    }
    await page.waitForTimeout(180);
    return;
  }
  if (state === "placeholder-open") {
    await page.waitForTimeout(120);
    return;
  }
  if (needsOpen) {
    await page.waitForTimeout(120);
  }
}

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
  const trigger = document.querySelector('[data-slot=select-trigger]') ?? document.querySelector('[data-slot=select-button]');
  const popup = document.querySelector('[data-slot=select-popup]') ?? document.querySelector('[data-slot=select-content]');
  const popupCard = document.querySelector('[data-slot=select-popup] > div:not(.scroll-arrow)') ?? popup;
  const list = document.querySelector('[data-slot=select-list]') ?? document.querySelector('.office-select__viewport');
  const items = [...document.querySelectorAll('[data-slot=select-item]')];
  const active = items.find((el) => el.hasAttribute('data-highlighted'));
  const selected = items.find((el) => el.hasAttribute('data-selected') || el.getAttribute('data-state') === 'checked');
  const disabled = items.find((el) => el.hasAttribute('data-disabled'));
  const indicator = selected?.querySelector('[data-slot=select-item-indicator]') ?? selected?.querySelector('.office-select__item-indicator');
  return {
    app,
    trigger: pick(trigger, ['height','fontSize','fontWeight','letterSpacing','lineHeight','paddingLeft','paddingRight','borderTopWidth','borderTopColor','borderRightColor','borderBottomColor','borderLeftColor','borderRadius','backgroundColor','color','boxShadow','opacity','textRendering']),
    popup: pick(popup, ['backgroundColor','borderTopWidth','borderRadius','boxShadow','maxHeight','paddingTop','paddingLeft']),
    popupCard: pick(popupCard, ['backgroundColor','borderTopWidth','borderRadius','boxShadow','maxHeight','paddingTop','paddingLeft']),
    list: pick(list, ['maxHeight','overflowY','paddingTop','paddingLeft']),
    item: {
      count: items.length,
      height: items[0] ? items[0].getBoundingClientRect().height : null,
      box: items[0] ? pick(items[0], ['display','gridTemplateColumns','columnGap','paddingTop','paddingBottom','paddingLeft','paddingRight','lineHeight','fontSize']) : null,
      selected: selected ? { text: selected.textContent.trim(), state: selected.getAttribute('data-state'), selected: selected.hasAttribute('data-selected') ? 'true' : null, backgroundColor: getComputedStyle(selected).backgroundColor } : null,
      active: active ? { text: active.textContent.trim(), backgroundColor: getComputedStyle(active).backgroundColor, color: getComputedStyle(active).color } : null,
      disabled: disabled ? { text: disabled.textContent.trim(), opacity: getComputedStyle(disabled).opacity } : null,
    },
    indicator: indicator ? { rect: (() => { const r = indicator.getBoundingClientRect(); return { width: r.width, height: r.height }; })(), html: indicator.innerHTML.slice(0, 240) } : null,
    triggerAttributes: trigger ? Object.fromEntries([...trigger.attributes].map((a) => [a.name, a.value])) : null,
    popupAttributes: popup ? Object.fromEntries([...popup.attributes].map((a) => [a.name, a.value])) : null,
    scroll: list ? { scrollTop: list.scrollTop, max: list.scrollHeight - list.clientHeight } : null,
    focus: document.activeElement?.getAttribute('data-slot') ?? document.activeElement?.tagName ?? null,
    bodyText: document.body.innerText.slice(0, 400),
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

async function capture(page, app, viewport, theme, state, log) {
  const stage = page.locator("[data-study-stage]").first();
  await stage.waitFor({ state: "visible", timeout: ACTION_TIMEOUT });
  await page.evaluate(() => document.fonts.ready);
  await page.addStyleTag({
    content: `*,*::before,*::after{animation-duration:0s!important;animation-delay:0s!important;transition:none!important;caret-color:transparent!important}`,
  });
  await prepare(page, app, state);
  await page.waitForTimeout(180);

  const geometry = await page.evaluate((appName) => {
    const stage = document.querySelector("[data-study-stage]");
    const trigger = document.querySelector("[data-slot=select-trigger]");
    const popup = document.querySelector("[data-slot=select-popup]") ?? document.querySelector("[data-slot=select-content]");
    const rect = (el) => {
      if (!el) return null;
      const r = el.getBoundingClientRect();
      if (r.width === 0 && r.height === 0) return null;
      return { x: r.x, y: r.y, width: r.width, height: r.height };
    };
    return { stage: rect(stage), trigger: rect(trigger), popup: rect(popup), appName };
  }, app);

  const viewportSize = page.viewportSize();
  const union = rectUnion([geometry.stage, geometry.popup]);
  const padding = 16;
  const clip = {
    x: Math.max(0, union.left - padding),
    y: Math.max(0, union.top - padding),
    width: Math.min(viewportSize.width, union.right + padding) - Math.max(0, union.left - padding),
    height: Math.min(viewportSize.height, union.bottom + padding) - Math.max(0, union.top - padding),
  };

  const destination = path.join(outRoot, app, viewport, theme, `${state}.png`);
  mkdirSync(path.dirname(destination), { recursive: true });
  await page.screenshot({ path: destination, clip, animations: "disabled" });
  if (state === "trigger-pressed") await page.mouse.up();

  const metrics = await page.evaluate(
    ({ script, app }) => {
      // eslint-disable-next-line no-new-func
      return new Function(`return (${script})`)()({ app });
    },
    { script: METRICS_SCRIPT, app },
  );

  // Keep the diagnostic attributes, drop the class string: it duplicates the
  // source and makes the evidence log several megabytes.
  delete metrics.bodyText;
  for (const key of ["triggerAttributes", "popupAttributes"]) {
    if (metrics[key]?.class) delete metrics[key].class;
  }

  log.push({
    app,
    viewport,
    theme,
    state,
    clip,
    geometry,
    metrics,
    screenshot: path.relative(root, destination),
  });
  console.log(
    `  ${app} ${viewport} ${theme} ${state} → ${clip.width.toFixed(0)}x${clip.height.toFixed(0)}`,
  );
}

async function main() {
  const { chromium } = await loadPlaywright();
  const servers = {};
  for (const app of apps) {
    if (!existsSync(APPS[app].dir)) {
      throw new Error(`${app} dist missing; build the harness app first`);
    }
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
            if (app === "spec" && SPEC_NA.has(state)) {
              console.log(`  spec ${folder} ${theme} ${state} → N/A`);
              continue;
            }
            const params = new URLSearchParams({ state, theme });
            for (let attempt = 1; attempt <= 2; attempt += 1) {
              try {
                await page.goto(`${servers[app].url}${APPS[app].prefix}?${params}`, {
                  waitUntil: "networkidle",
                });
                await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true", null, {
                  timeout: ACTION_TIMEOUT,
                });
                await capture(page, app, folder, theme, state, log);
                break;
              } catch (error) {
                if (attempt === 2) throw error;
                console.warn(`  retry ${app} ${folder} ${theme} ${state}: ${error.message.split("\n")[0]}`);
              }
            }
            // Reset any popup/scroll between states.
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
