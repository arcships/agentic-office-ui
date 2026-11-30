#!/usr/bin/env node
/**
 * Select interaction probe (issue #265).
 *
 * Replays the discovered keyboard/pointer transitions against the upstream
 * reference and the current OfficeSelect. The output is runtime evidence for
 * the state/interaction graph, not a pass/fail gate.
 *
 *   node tools/select-study/interaction-probe.mjs
 */
import { createReadStream, existsSync, mkdirSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import process from "node:process";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outFile = path.join(root, "docs/testing/select-study/interaction-probe.json");

const APPS = {
  reference: path.join(root, "tools/extend-reference/dist"),
  subject: path.join(root, "tools/vue-reference/dist"),
};
const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".woff2": "font/woff2",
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
  const candidate =
    process.env.PLAYWRIGHT_MODULE ??
    path.join(process.env.HOME ?? "", ".local/share/mise/installs/playwright/latest/node_modules/playwright");
  const module = await import(pathToFileURL(path.join(candidate, "index.mjs")).href);
  return module;
}

const SNAPSHOT = `(() => {
  const trigger = document.querySelector('[data-slot=select-trigger]');
  const items = [...document.querySelectorAll('[data-slot=select-item]')];
  const activeElement = document.activeElement;
  const itemText = (el) => el?.textContent?.trim() ?? null;
  return {
    expanded: trigger?.getAttribute('aria-expanded') ?? null,
    triggerText: trigger?.textContent?.trim() ?? null,
    placeholder: trigger?.hasAttribute('data-placeholder') || trigger?.getAttribute('data-placeholder') === '' ? true : null,
    popup: Boolean(document.querySelector('[data-slot=select-popup], [data-slot=select-content]')),
    popupInfo: (() => {
      const el = document.querySelector('[data-slot=select-popup], [data-slot=select-content]');
      if (!el) return null;
      const style = getComputedStyle(el);
      const rect = el.getBoundingClientRect();
      return { display: style.display, visibility: style.visibility, hidden: el.hidden, rect: { width: rect.width, height: rect.height }, attrs: Object.fromEntries([...el.attributes].map((a) => [a.name, a.value])) };
    })(),
    active: itemText(items.find((item) => item.hasAttribute('data-highlighted'))),
    selected: itemText(items.find((item) => item.hasAttribute('data-selected') || item.getAttribute('data-state') === 'checked')),
    focused: itemText(activeElement?.closest?.('[data-slot=select-item]')) ?? activeElement?.getAttribute?.('data-slot') ?? activeElement?.tagName ?? null,
    disabled: items.filter((item) => item.hasAttribute('data-disabled')).map((item) => ({ text: itemText(item), tabIndex: item.tabIndex })),
    scrollTop: document.querySelector('[data-slot=select-list], .office-select__viewport')?.scrollTop ?? null,
  };
})()`;

async function snapshot(page) {
  return page.evaluate(SNAPSHOT);
}

async function popupLocator(page, app) {
  return page
    .locator(app === "reference" ? "[data-slot=select-popup]" : "[data-slot=select-content]")
    .first();
}

async function open(page, app) {
  const trigger = page.locator("[data-slot=select-trigger]").first();
  const popup = await popupLocator(page, app);
  if ((await popup.count()) && (await popup.isVisible())) return;
  await trigger.focus();
  if (app === "subject") {
    await trigger.click();
  } else {
    await page.keyboard.press("Enter");
  }
  await popup.waitFor({ state: "visible", timeout: 5_000 });
  await page.waitForTimeout(120);
}

const SCENARIOS = {
  "keyboard-navigation": async (page, app, steps) => {
    const trigger = page.locator("[data-slot=select-trigger]").first();
    await trigger.focus();
    steps.push({ action: "focus trigger", ...(await snapshot(page)) });
    await page.keyboard.press("Enter");
    const popup = await popupLocator(page, app);
    await popup.waitFor({ state: "visible", timeout: 5_000 });
    await page.waitForTimeout(120);
    steps.push({ action: "Enter", ...(await snapshot(page)) });
    for (const key of ["ArrowDown", "ArrowDown", "ArrowUp", "End", "Home"]) {
      await page.keyboard.press(key);
      await page.waitForTimeout(60);
      steps.push({ action: key, ...(await snapshot(page)) });
    }
    await page.keyboard.press("Escape");
    await page.waitForTimeout(120);
    steps.push({ action: "Escape", ...(await snapshot(page)) });
  },

  "typeahead-and-commit": async (page, app, steps) => {
    await open(page, app);
    steps.push({ action: "open", ...(await snapshot(page)) });
    await page.keyboard.type("pr", { delay: 60 });
    await page.waitForTimeout(120);
    steps.push({ action: 'type "pr"', ...(await snapshot(page)) });
    await page.keyboard.press("Enter");
    await page.waitForTimeout(180);
    steps.push({ action: "Enter", ...(await snapshot(page)) });
  },

  "disabled-skip": async (page, app, steps) => {
    await open(page, app);
    steps.push({ action: "open", ...(await snapshot(page)) });
    await page.keyboard.press("End");
    await page.waitForTimeout(80);
    steps.push({ action: "End", ...(await snapshot(page)) });
    await page.keyboard.press("ArrowDown");
    await page.waitForTimeout(80);
    steps.push({ action: "ArrowDown at end", ...(await snapshot(page)) });
  },

  "space-then-tab": async (page, app, steps) => {
    const trigger = page.locator("[data-slot=select-trigger]").first();
    await trigger.focus();
    await page.keyboard.press("Space");
    await page.waitForTimeout(500);
    steps.push({ action: "Space", ...(await snapshot(page)) });
    await page.keyboard.press("Escape");
    await page.waitForTimeout(300);
    steps.push({ action: "Escape", ...(await snapshot(page)) });
    await page.keyboard.press("Enter");
    await page.waitForTimeout(500);
    steps.push({ action: "Enter", ...(await snapshot(page)) });
    await page.keyboard.press("Tab");
    await page.waitForTimeout(300);
    steps.push({ action: "Tab", ...(await snapshot(page)) });
  },

  "arrow-opens": async (page, app, steps) => {
    const trigger = page.locator("[data-slot=select-trigger]").first();
    await trigger.focus();
    await page.keyboard.press("ArrowDown");
    await page.waitForTimeout(600);
    steps.push({ action: "ArrowDown on closed trigger", ...(await snapshot(page)) });
  },

  "outside-click": async (page, app, steps) => {
    await open(page, app);
    steps.push({ action: "open", ...(await snapshot(page)) });
    await page.mouse.click(4, 4);
    await page.waitForTimeout(180);
    steps.push({ action: "click outside", ...(await snapshot(page)) });
  },

  "hover-disabled": async (page, app, steps) => {
    await open(page, app);
    steps.push({ action: "open", ...(await snapshot(page)) });
    const items = page.locator("[data-slot=select-item]");
    const box = await items.nth((await items.count()) - 1).boundingBox();
    if (box) await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.waitForTimeout(120);
    steps.push({ action: "hover disabled item", ...(await snapshot(page)) });
  },

  "scroll-arrow": async (page, app, steps) => {
    if (app === "subject") {
      await open(page, app);
    } else {
      await page.waitForSelector('[role="listbox"]', { timeout: 5_000 });
    }
    await page.waitForTimeout(120);
    steps.push({ action: "scroll state", ...(await snapshot(page)) });
    const arrow = page.locator("[data-slot=select-scroll-down-arrow]").first();
    if (await arrow.count()) {
      const box = await arrow.boundingBox();
      if (box) {
        await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
        await page.waitForTimeout(250);
      }
      steps.push({ action: "hover down arrow", ...(await snapshot(page)) });
    } else {
      steps.push({ action: "hover down arrow", note: "no scroll arrow in subject", ...(await snapshot(page)) });
    }
  },
};

const SCENARIO_STATE = {
  "keyboard-navigation": "keyboard",
  "typeahead-and-commit": "keyboard",
  "disabled-skip": "open",
  "space-then-tab": "keyboard",
  "arrow-opens": "keyboard",
  "outside-click": "open",
  "hover-disabled": "open",
  "scroll-arrow": "scroll",
};

async function main() {
  const { chromium } = await loadPlaywright();
  const servers = {};
  for (const [app, dir] of Object.entries(APPS)) {
    servers[app] = await serve(dir);
  }

  const browser = await chromium.launch({ headless: true });
  const results = [];
  try {
    for (const app of Object.keys(APPS)) {
      const context = await browser.newContext({
        viewport: { width: 1440, height: 900 },
        deviceScaleFactor: 2,
        colorScheme: "light",
        reducedMotion: "reduce",
      });
      const page = await context.newPage();
      for (const [name, scenario] of Object.entries(SCENARIOS)) {
        const state = SCENARIO_STATE[name];
        const params = new URLSearchParams({ state, theme: "light" });
        await page.goto(`${servers[app].url}/select-study.html?${params}`, {
          waitUntil: "networkidle",
        });
        await page.waitForFunction(() => document.documentElement.dataset.studyReady === "true");
        const steps = [];
        try {
          await scenario(page, app, steps);
        } catch (error) {
          steps.push({ action: "error", message: error.message.split("\n")[0] });
        }
        results.push({ app, scenario: name, state, steps });
        console.log(`${app} ${name}: ${steps.length} step(s)`);
        await page.goto("about:blank");
      }
      await context.close();
    }
  } finally {
    await browser.close();
    for (const { server } of Object.values(servers)) server.close();
  }

  mkdirSync(path.dirname(outFile), { recursive: true });
  writeFileSync(outFile, `${JSON.stringify({ generatedAt: new Date().toISOString(), results }, null, 2)}\n`);
  console.log(`▸ ${path.relative(root, outFile)}`);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
