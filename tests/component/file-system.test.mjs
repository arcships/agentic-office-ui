// Issue #300 — FileSystem upstream four-view contract.
import assert from "node:assert/strict";
import test, { after } from "node:test";
import { readFileSync } from "node:fs";
import path from "node:path";
import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register({ url: "http://localhost/" });
const { createRequire } = await import("node:module");
const { pathToFileURL } = await import("node:url");
const requireFromDemo = createRequire(new URL("../../apps/demo/package.json", import.meta.url));
const vue = await import(pathToFileURL(requireFromDemo.resolve("vue")).href);
const ui = await import(pathToFileURL(requireFromDemo.resolve("@arcships/vue-ui")).href);
const { createApp, h, nextTick } = vue;
const {
  FileSystem,
  buildFileSystemIndex,
  fileSystemAncestors,
  fileSystemEntries,
  fileSystemPreviewUrl,
  formatFileSystemSize,
} = ui;

after(() => GlobalRegistrator.unregister());
const ROOT = path.resolve(import.meta.dirname, "../..");

const ITEMS = [
  { id: "invoices", name: "Invoices", kind: "folder", children: [
    { id: "invoice-pdf", name: "invoice-0881.pdf", kind: "file", size: 38_912, mime: "application/pdf" },
    { id: "invoice-scan", name: "invoice-scan.png", kind: "file", size: 286_720, mime: "image/png", thumbnailUrl: "data:image/png;base64,AA==" },
  ] },
  { id: "archive", name: "Archive", kind: "folder", children: [] },
  { id: "beta", name: "beta-notes.txt", kind: "file", size: 2048, mime: "text/plain", updatedAt: "2026-11-18T07:20:00.000Z" },
  { id: "alpha", name: "alpha-contract.pdf", kind: "file", size: 1_310_720, mime: "application/pdf" },
  { id: "doc", name: "terms.docx", kind: "file", size: 38_000, mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
  { id: "deck", name: "deck.pptx", kind: "file", size: 1_000_000, mime: "application/vnd.openxmlformats-officedocument.presentationml.presentation" },
  { id: "sheet", name: "book.xlsx", kind: "file", size: 40_000, mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
];

function mount(component, props = {}, slots) {
  document.body.innerHTML = "";
  const host = document.createElement("div");
  document.body.append(host);
  const warnings = [];
  const app = createApp({ render: () => h(component, props, slots) });
  app.config.warnHandler = (message) => warnings.push(message);
  app.mount(host);
  return {
    app, host, warnings,
    cleanup: async () => { app.unmount(); await nextTick(); host.remove(); document.body.innerHTML = ""; },
  };
}
async function flush(ms = 30) {
  await nextTick();
  await new Promise((resolve) => setTimeout(resolve, ms));
  await nextTick();
}
const bySlot = (slot, root = document) => root.querySelector(`[data-slot="${slot}"]`);
const allBySlot = (slot, root = document) => [...root.querySelectorAll(`[data-slot="${slot}"]`)];
const rowFor = (id) => document.querySelector(`[data-slot="file-system-item"][data-item-id="${id}"]`);
function click(target) {
  target.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, button: 0 }));
}
function dblclick(target) {
  target.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true, button: 0 }));
}
function keydown(target, key) {
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }));
}

test("file index keeps folders-first children and upstream decimal sizes", () => {
  const index = buildFileSystemIndex(ITEMS);
  assert.deepEqual(
    fileSystemEntries(index, null).map((node) => node.item.id),
    ["archive", "invoices", "alpha", "beta", "sheet", "deck", "doc"],
  );
  assert.deepEqual(fileSystemEntries(index, "invoices").map((node) => node.item.id), ["invoice-pdf", "invoice-scan"]);
  assert.deepEqual(fileSystemAncestors(index, "invoices").map((node) => node.path), ["Invoices"]);
  assert.equal(formatFileSystemSize(2048), "2.05 KB");
  assert.equal(formatFileSystemSize(1_310_720), "1.31 MB");
  assert.equal(formatFileSystemSize(999), "999 bytes");
  assert.equal(formatFileSystemSize(undefined), null);
  assert.ok(fileSystemPreviewUrl(index.nodes.get("invoice-scan").item));
  assert.equal(fileSystemPreviewUrl(index.nodes.get("invoice-pdf").item), null);
  const duplicate = buildFileSystemIndex([
    { id: "dup", name: "one", kind: "file" },
    { id: "dup", name: "two", kind: "file" },
  ]);
  assert.deepEqual(duplicate.duplicateIds, ["dup"]);
  assert.equal(duplicate.nodes.get("dup").item.name, "one");
});

test("default icons view renders the upstream tabs, toolbar and name order", async () => {
  const mounted = mount(FileSystem, { items: ITEMS, title: "Workspace" });
  try {
    assert.equal(bySlot("file-system").getAttribute("data-view"), "icons");
    assert.equal(bySlot("file-system").getAttribute("aria-label"), "Workspace");
    assert.equal(bySlot("file-system").textContent.includes("Workspace"), true);
    assert.equal(bySlot("file-system-icons").getAttribute("data-slot"), "file-system-icons");
    assert.deepEqual(
      allBySlot("file-system-item").map((row) => row.getAttribute("data-item-id")),
      ["alpha", "archive", "beta", "sheet", "deck", "invoices", "doc"],
    );
    const tabs = [...document.querySelectorAll('[role="tab"]')].map((node) => node.getAttribute("aria-label"));
    assert.deepEqual(tabs, ["Grid view", "List view", "Columns view", "Gallery view"]);
    assert.ok(bySlot("file-system-toolbar"));
    assert.ok(document.querySelector('input[aria-label="Search"]'));
    assert.ok(document.querySelector('button[aria-label="Sort"]'));
    assert.ok(document.querySelector('button[aria-label="Filter"]'));
    assert.deepEqual(mounted.warnings, []);
  } finally { await mounted.cleanup(); }
});

test("view tabs switch all four surfaces and emit update:view", async () => {
  const changes = [];
  const mounted = mount(FileSystem, { items: ITEMS, "onUpdate:view": (view) => changes.push(view) });
  try {
    click(document.querySelector('[aria-label="List view"]'));
    await flush();
    assert.ok(bySlot("file-system-list"));
    click(document.querySelector('[aria-label="Columns view"]'));
    await flush();
    assert.ok(bySlot("file-system-columns"));
    click(document.querySelector('[aria-label="Gallery view"]'));
    await flush();
    assert.ok(bySlot("file-system-gallery"));
    click(document.querySelector('[aria-label="Grid view"]'));
    await flush();
    assert.ok(bySlot("file-system-icons"));
    assert.deepEqual(changes, ["list", "columns", "gallery", "icons"]);
  } finally { await mounted.cleanup(); }
});

test("selection, folder open, title and back history follow navigation", async () => {
  const selections = [];
  const opened = [];
  const mounted = mount(FileSystem, {
    items: ITEMS,
    "onSelection-change": (item) => selections.push(item?.id ?? null),
    "onOpen-folder": (item) => opened.push(item.id),
  });
  try {
    click(rowFor("alpha"));
    await flush();
    assert.equal(selections.at(-1), "alpha");
    dblclick(rowFor("invoices"));
    await flush();
    assert.deepEqual(opened, ["invoices"]);
    assert.equal(bySlot("file-system").getAttribute("data-current-folder-id"), "invoices");
    assert.match(bySlot("file-system").textContent, /Invoices/);
    assert.ok(rowFor("invoice-pdf"));
    click(document.querySelector('button[aria-label="Back"]'));
    await flush();
    assert.ok(rowFor("alpha"));
  } finally { await mounted.cleanup(); }
});

test("list view expands folders inline with disclosure controls", async () => {
  const mounted = mount(FileSystem, { items: ITEMS, defaultView: "list" });
  try {
    assert.equal(allBySlot("file-system-item").length, 7);
    const folder = rowFor("invoices");
    const disclosure = folder.querySelector(".fs-list__disclosure");
    click(disclosure);
    await flush();
    assert.ok(rowFor("invoice-pdf"));
    assert.ok(rowFor("invoice-scan"));
    assert.equal(folder.querySelector(".is-open") !== null, true);
    click(disclosure);
    await flush();
    assert.equal(rowFor("invoice-pdf"), null);
  } finally { await mounted.cleanup(); }
});

test("columns view adds child columns and shows file information", async () => {
  const mounted = mount(FileSystem, { items: ITEMS, defaultView: "columns" });
  try {
    assert.equal(document.querySelectorAll(".fs-column").length, 1);
    click(document.querySelector('.fs-column [data-item-id="invoices"].fs-column__row'));
    await flush();
    assert.equal(document.querySelectorAll(".fs-column").length, 2);
    assert.ok(rowFor("invoice-pdf"));
    click(rowFor("invoice-pdf"));
    await flush();
    assert.ok(document.querySelector(".fs-columns__info"));
    assert.match(document.querySelector(".fs-columns__info").textContent, /invoice-0881\.pdf/);
    assert.match(document.querySelector(".fs-columns__info").textContent, /PDF Document/);
  } finally { await mounted.cleanup(); }
});

test("gallery view stages the active file and selects strip entries", async () => {
  const mounted = mount(FileSystem, { items: ITEMS, defaultView: "gallery" });
  try {
    assert.ok(document.querySelector(".fs-gallery__stage"));
    assert.match(document.querySelector(".fs-gallery__info").textContent, /alpha-contract\.pdf/);
    const invoicesTile = [...document.querySelectorAll(".fs-gallery__tile")].find((node) =>
      node.getAttribute("aria-label")?.toLowerCase().includes("invoices"));
    dblclick(invoicesTile);
    await flush();
    const invoiceTile = [...document.querySelectorAll(".fs-gallery__tile")].find((node) =>
      node.getAttribute("aria-label")?.includes("invoice-scan.png"));
    assert.ok(invoiceTile);
    click(invoiceTile);
    await flush();
    assert.match(document.querySelector(".fs-gallery__info").textContent, /invoice-scan\.png/);
    assert.match(document.querySelector(".fs-gallery__info").textContent, /PNG Image/);
  } finally { await mounted.cleanup(); }
});

test("search narrows tiles and reports the result count", async () => {
  const mounted = mount(FileSystem, { items: ITEMS });
  try {
    const input = document.querySelector('input[aria-label="Search"]');
    input.value = "invoice";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    await flush();
    assert.deepEqual(
      allBySlot("file-system-item").map((row) => row.getAttribute("data-item-id")),
      ["invoices"],
    );
    assert.match(bySlot("file-system").textContent, /1 results/);
    input.value = "no-such-file";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    await flush();
    assert.ok(bySlot("file-system-empty"));
    assert.match(bySlot("file-system").textContent, /No results for/);
  } finally { await mounted.cleanup(); }
});

test("filter menu exposes the upstream file/date branches and filters types", async () => {
  const mounted = mount(FileSystem, { items: ITEMS });
  try {
    click(document.querySelector('button[aria-label="Filter"]'));
    await flush();
    assert.match(document.querySelector(".fs-filter-menu").textContent, /File type/);
    assert.match(document.querySelector(".fs-filter-menu").textContent, /Date modified/);
    assert.match(document.querySelector(".fs-filter-menu").textContent, /Date created/);
    const fileType = [...document.querySelectorAll(".fs-menu-item--sub")].find((node) => node.textContent.includes("File type"));
    click(fileType);
    await flush();
    assert.match(document.querySelector(".fs-filter-menu").textContent, /PDF/);
    assert.match(document.querySelector(".fs-filter-menu").textContent, /TXT/);
    const pdf = [...document.querySelectorAll(".fs-menu-check")].find((node) => node.textContent.trim() === "PDF");
    const checkbox = pdf.querySelector("input");
    checkbox.checked = true;
    checkbox.dispatchEvent(new Event("change", { bubbles: true }));
    await flush();
    assert.deepEqual(
      allBySlot("file-system-item").map((row) => row.getAttribute("data-item-id")),
      ["alpha", "invoices"],
    );
  } finally { await mounted.cleanup(); }
});

test("sort menu changes name order and direction", async () => {
  const mounted = mount(FileSystem, { items: ITEMS });
  try {
    click(document.querySelector('button[aria-label="Sort"]'));
    await flush();
    const size = [...document.querySelectorAll(".fs-sort-menu .fs-menu-item")].find((node) => node.textContent.trim() === "Size");
    click(size);
    await flush();
    assert.equal(rowFor("sheet").getAttribute("data-item-id"), "sheet");
    assert.equal(allBySlot("file-system-item")[0].getAttribute("data-item-id"), "archive");
    click(document.querySelector('button[aria-label="Sort"]'));
    await flush();
    const sizeAgain = [...document.querySelectorAll(".fs-sort-menu .fs-menu-item")].find((node) => node.textContent.trim() === "Size");
    click(sizeAgain);
    await flush();
    assert.equal(allBySlot("file-system-item")[0].getAttribute("data-item-id"), "alpha");
  } finally { await mounted.cleanup(); }
});

test("keyboard arrows move the roving selection", async () => {
  const selections = [];
  const mounted = mount(FileSystem, { items: ITEMS, "onSelection-change": (item) => selections.push(item?.id ?? null) });
  try {
    keydown(bySlot("file-system"), "ArrowDown");
    await flush();
    assert.equal(selections.at(-1), "archive");
    keydown(bySlot("file-system"), "ArrowDown");
    await flush();
    assert.equal(selections.at(-1), "beta");
    keydown(bySlot("file-system"), "End");
    await flush();
    assert.equal(selections.at(-1), "doc");
    keydown(bySlot("file-system"), "Home");
    await flush();
    assert.equal(selections.at(-1), "alpha");
  } finally { await mounted.cleanup(); }
});

test("empty, loading and error states replace the body", async () => {
  const empty = mount(FileSystem, { items: [] });
  try { assert.ok(bySlot("file-system-empty")); } finally { await empty.cleanup(); }
  const loading = mount(FileSystem, { items: ITEMS, loading: true });
  try { assert.ok(bySlot("file-system-loading")); } finally { await loading.cleanup(); }
  const error = mount(FileSystem, { items: ITEMS, error: "Files failed." });
  try { assert.equal(bySlot("file-system-error").textContent.trim(), "Files failed."); } finally { await error.cleanup(); }
});

test("getFileUrl resolves and the preview slot receives all four viewer kinds", async () => {
  const requested = [];
  const opened = [];
  const mounted = mount(
    FileSystem,
    {
      items: ITEMS,
      "onOpen-file": (item) => opened.push(item.id),
      getFileUrl: (item) => { requested.push(item.id); return `/resolved/${item.name}`; },
    },
    {
      preview: ({ item, url }) => h("div", { "data-testid": "fs-preview-slot" }, `${item.name}|${url}`),
    },
  );
  try {
    for (const id of ["alpha", "doc", "deck", "sheet"]) {
      dblclick(rowFor(id));
      await flush();
      assert.match(document.querySelector('[data-testid="fs-preview-slot"]').textContent, new RegExp(`/resolved/`));
      assert.equal(document.querySelector('[role="dialog"]') !== null, true);
      click(document.querySelector(".fs-preview__close"));
      await flush();
    }
    assert.deepEqual(opened, ["alpha", "doc", "deck", "sheet"]);
    assert.deepEqual(requested, ["alpha", "doc", "deck", "sheet"]);
  } finally { await mounted.cleanup(); }
});

test("the block uses an equivalent native tree and documents the beta decision", () => {
  const pkg = JSON.parse(readFileSync(path.join(ROOT, "packages/vue-ui/package.json"), "utf8"));
  assert.equal(pkg.dependencies["@pierre/trees"], undefined);
  const source = readFileSync(path.join(ROOT, "packages/vue-ui/src/components/FileSystem.vue"), "utf8");
  for (const marker of ["fs-icons", "fs-list", "fs-columns", "fs-gallery", "getFileUrl", "name=\"preview\""]) {
    assert.ok(source.includes(marker), `source contains ${marker}`);
  }
});
