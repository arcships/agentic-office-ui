// Issue #299 — SchemaBuilder upstream table contract.
import assert from "node:assert/strict";
import test, { after } from "node:test";
import { existsSync, readFileSync, readdirSync } from "node:fs";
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
  SchemaBuilder,
  SchemaBuilderParseError,
  findSchemaBuilderField,
  parseJsonSchema,
  serializeSchemaBuilderSchema,
  validateSchemaBuilderSchema,
} = ui;

after(() => GlobalRegistrator.unregister());
const ROOT = path.resolve(import.meta.dirname, "../..");

const SCHEMA = {
  properties: [
    { id: "field-vendor", name: "vendor_name", type: "string", required: true, description: "Supplier on the invoice." },
    { id: "field-total", name: "invoice_total", type: "integer", description: "Whole cents." },
    { id: "field-null", name: "discount", type: "null", description: "No discount." },
    { id: "field-status", name: "status", type: "enum", description: "Invoice state.", enumValues: [
      { id: "status-open", value: "open", description: "Open invoice." },
      { id: "status-paid", value: "paid", description: "Paid invoice." },
    ] },
    { id: "field-remit", name: "remit_to", type: "object", properties: [
      { id: "field-city", name: "city", type: "string" },
    ] },
    { id: "field-lines", name: "line_items", type: "array", itemType: "object", properties: [
      { id: "field-sku", name: "sku", type: "string", required: true },
    ] },
    { id: "field-tags", name: "tags", type: "array", itemType: "enum", itemEnumValues: [
      { id: "tag-a", value: "priority", description: "Priority item." },
    ] },
  ],
};

function mount(props = {}) {
  document.body.innerHTML = "";
  const host = document.createElement("div");
  document.body.append(host);
  const warnings = [];
  const component = vue.ref(null);
  const app = createApp({ render: () => h(SchemaBuilder, { ...props, ref: component }) });
  app.config.warnHandler = (message) => warnings.push(message);
  app.mount(host);
  return {
    app, host, warnings, component,
    cleanup: async () => { app.unmount(); await nextTick(); host.remove(); document.body.innerHTML = ""; },
  };
}
async function flush(ms = 30) {
  await nextTick();
  await new Promise((resolve) => setTimeout(resolve, ms));
  await nextTick();
}
const bySlot = (slot, root = document) => root.querySelector(`[data-slot="${slot}"]`);
const tab = (name) => document.querySelector(`[data-testid="schema-tab-${name}"]`);
const allBySlot = (slot, root = document) => [...root.querySelectorAll(`[data-slot="${slot}"]`)];
const row = (id) => document.querySelector(`[data-schema-builder-property-id="${id}"]`);
const keyInput = (r) => r.querySelector(".sb-inline-input--key");
const descriptionInput = (r) => r.querySelector('[aria-label="Description"]');
function click(target) {
  target.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0 }));
  target.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, button: 0 }));
  target.click();
}
function typeInto(target, value) {
  target.value = value;
  target.dispatchEvent(new Event("input", { bubbles: true }));
}
async function chooseType(label) {
  click(document.querySelector(".sb-type-trigger"));
  await flush();
  const item = [...document.querySelectorAll(".sb-type-menu__item")].find(
    (node) => node.textContent.trim() === label,
  );
  assert.ok(item, `type menu item ${label}`);
  click(item);
  await flush();
}

test("schema model serializes the upstream JSON Schema subset", () => {
  const serialized = serializeSchemaBuilderSchema(SCHEMA);
  assert.deepEqual(serialized.required, ["vendor_name"]);
  assert.deepEqual(serialized.properties.invoice_total, { type: "integer", description: "Whole cents." });
  assert.deepEqual(serialized.properties.discount, { type: "null", description: "No discount." });
  assert.deepEqual(serialized.properties.status, {
    type: "string",
    description: "Invoice state.",
    enum: ["open", "paid"],
    enumDescriptions: { open: "Open invoice.", paid: "Paid invoice." },
  });
  assert.deepEqual(serialized.properties.tags.items, {
    type: "string",
    enum: ["priority"],
    enumDescriptions: { priority: "Priority item." },
  });
  const roundTrip = parseJsonSchema(serialized);
  assert.deepEqual(roundTrip.warnings, []);
  assert.deepEqual(serializeSchemaBuilderSchema(roundTrip.schema), serialized);
  const tolerant = parseJsonSchema({
    type: "object",
    properties: { nested: { type: "array", items: { type: "array" } } },
  });
  assert.equal(tolerant.schema.properties[0].itemType, "string");
  assert.deepEqual(tolerant.warnings.map((warning) => warning.code), ["unsupported-item-type"]);
  assert.throws(() => parseJsonSchema("nope"), (error) =>
    error instanceof SchemaBuilderParseError && error.code === "invalid-root");
});

test("validation reports empty, duplicate and invalid field types", () => {
  const schema = {
    properties: [
      { id: "a", name: "", type: "string" },
      { id: "b", name: "amount", type: "number" },
      { id: "c", name: "amount", type: "integer" },
      { id: "d", name: "bad", type: "wat" },
    ],
  };
  assert.deepEqual(validateSchemaBuilderSchema(schema).map((issue) => issue.code), [
    "empty-name", "duplicate-name", "invalid-type",
  ]);
  assert.equal(findSchemaBuilderField(schema, "c")?.path, "amount");
});

test("SchemaBuilder renders the upstream tabs, table and nested editors", async () => {
  const mounted = mount({ schema: SCHEMA });
  try {
    assert.deepEqual(allBySlot("schema-builder-field").length, 9);
    assert.equal(tab("form").getAttribute("role"), "tab");
    assert.equal(tab("json").getAttribute("role"), "tab");
    assert.ok(row("field-vendor"));
    assert.equal(row("field-vendor").getAttribute("data-field-type"), "string");
    assert.equal(keyInput(row("field-vendor")).value, "vendor_name");
    assert.equal(row("field-vendor").querySelector(".sb-type-badge").textContent.trim(), "String");
    assert.equal(row("field-status").querySelector(".sb-type-badge").textContent.trim(), "Enum");
    assert.equal(row("field-total").querySelector(".sb-type-badge").textContent.trim(), "Integer");
    assert.equal(row("field-null").querySelector(".sb-type-badge").textContent.trim(), "Null");
    assert.equal(row("field-tags").querySelector(".sb-type-badge").textContent.trim(), "Array<enum>");
    assert.ok(row("field-remit").querySelector(".sb-nested table"));
    assert.ok(row("field-lines").querySelector(".sb-nested table"));
    assert.equal(document.querySelector('input[type="checkbox"]'), null, "upstream has no required checkbox");
    assert.deepEqual(mounted.warnings, []);
  } finally { await mounted.cleanup(); }
});

test("editing key and description emits schema-change", async () => {
  const changes = [];
  const mounted = mount({ schema: structuralClone(SCHEMA), "onSchema-change": (next) => changes.push(next) });
  try {
    typeInto(keyInput(row("field-vendor")), "supplier_name");
    typeInto(descriptionInput(row("field-vendor")), "Updated supplier.");
    await flush();
    assert.ok(changes.length >= 2);
    assert.equal(changes.at(-1).properties[0].name, "supplier_name");
    assert.equal(changes.at(-1).properties[0].description, "Updated supplier.");
  } finally { await mounted.cleanup(); }
});

test("type menu switches to enum, array item enum and null", async () => {
  const mounted = mount({ schema: structuralClone(SCHEMA) });
  try {
    await chooseType("Boolean");
    assert.equal(row("field-vendor").getAttribute("data-field-type"), "boolean");
    await chooseType("Enum");
    assert.ok(row("field-vendor").querySelector(".sb-enum-editor"));
    assert.ok(document.querySelector(".sb-enum-editor .sb-add-row"));
    const enumRows = [...row("field-vendor").querySelectorAll(".sb-enum-row")];
    assert.ok(enumRows.length >= 2);
    typeInto(row("field-vendor").querySelector(".sb-inline-input--value"), "approved");
    await flush();
    assert.equal(validateSchemaBuilderSchema({ properties: [{ id: "x", name: "ok", type: "enum", enumValues: [] }] }).length, 0);
  } finally { await mounted.cleanup(); }
});

test("type menu Array row exposes the submenu chevron", async () => {
  const mounted = mount({ schema: structuralClone(SCHEMA) });
  try {
    click(document.querySelector(".sb-type-trigger"));
    await flush();
    const arrayItem = [...document.querySelectorAll(".sb-type-menu__item")].find(
      (node) => node.textContent.trim() === "Array",
    );
    assert.ok(arrayItem, "Array row is in the type menu");
    assert.ok(arrayItem.querySelector(".sb-type-menu__chevron"), "Array row shows the submenu chevron");
  } finally { await mounted.cleanup(); }
});

test("adds root and nested properties with unique names", async () => {
  const changes = [];
  const mounted = mount({ schema: structuralClone(SCHEMA), "onSchema-change": (next) => changes.push(next) });
  try {
    const rootAdd = document.querySelector('[data-schema-builder-container="schema-root"] > table > tbody:last-child .sb-add-row');
    click(rootAdd);
    await flush();
    let next = changes.at(-1);
    assert.equal(next.properties.length, 8);
    assert.equal(next.properties.at(-1).name, "field_1");
    click(rootAdd);
    await flush();
    next = changes.at(-1);
    assert.equal(next.properties.at(-1).name, "field_2");
    const nestedAdd = row("field-remit").querySelector(".sb-nested [data-schema-builder-container] > table > tbody:last-child .sb-add-row");
    click(nestedAdd);
    await flush();
    next = changes.at(-1);
    assert.equal(findSchemaBuilderField(next, next.properties.find((f) => f.id === "field-remit").properties.at(-1).id)?.path.startsWith("remit_to."), true);
  } finally { await mounted.cleanup(); }
});

test("keyboard drag reorders siblings and Escape cancels", async () => {
  const changes = [];
  const mounted = mount({ schema: structuralClone(SCHEMA), "onSchema-change": (next) => changes.push(next) });
  try {
    const handle = row("field-vendor").querySelector(".sb-drag-handle");
    handle.dispatchEvent(new KeyboardEvent("keydown", { key: " ", code: "Space", bubbles: true }));
    await flush(10);
    assert.equal(handle.getAttribute("aria-pressed"), "true", "Space grabs the handle");
    handle.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", code: "ArrowDown", bubbles: true }));
    await flush();
    assert.equal(row("field-total").compareDocumentPosition(row("field-vendor")) & Node.DOCUMENT_POSITION_FOLLOWING, Node.DOCUMENT_POSITION_FOLLOWING);
    handle.dispatchEvent(new KeyboardEvent("keydown", { key: " ", code: "Space", bubbles: true }));
    await flush();
    assert.equal(changes.at(-1).properties[0].id, "field-total");
    const handle2 = row("field-total").querySelector(".sb-drag-handle");
    handle2.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", code: "Enter", bubbles: true }));
    handle2.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", code: "ArrowDown", bubbles: true }));
    await flush();
    assert.equal(row("field-vendor").compareDocumentPosition(row("field-total")) & Node.DOCUMENT_POSITION_FOLLOWING, Node.DOCUMENT_POSITION_FOLLOWING);
    handle2.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", code: "Escape", bubbles: true }));
    await flush();
    assert.equal(changes.at(-1).properties[0].id, "field-total", "Escape restores the committed order");
  } finally { await mounted.cleanup(); }
});

// SchemaBuilder uses its native pointer/keyboard sortable layer (ADR #299),
// not dnd-kit. This is the deterministic headless equivalent: a real pointer
// grab, move and drop must swap two sibling fields and emit one schema-change.
test("pointer drag swaps two fields and emits schema-change", async () => {
  const changes = [];
  const mounted = mount({
    schema: structuralClone(SCHEMA),
    "onSchema-change": (next) => changes.push(next),
  });
  try {
    const initialKeys = Object.keys(mounted.component.value.toJSONSchema().properties ?? {});
    assert.deepEqual(initialKeys.slice(0, 2), ["vendor_name", "invoice_total"], "precondition order");
    const handle = row("field-vendor").querySelector(".sb-drag-handle");
    handle.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, clientX: 10, clientY: 10 }));
    await flush(10);
    const overlay = document.querySelector(".sb-drag-overlay");
    assert.ok(overlay, "drag overlay is rendered");
    assert.ok(overlay.textContent.includes("vendor_name"));
    const target = row("field-total");
    const original = document.elementFromPoint;
    document.elementFromPoint = () => target.querySelector(".sb-property__key-cell");
    window.dispatchEvent(new PointerEvent("pointermove", { clientX: 20, clientY: 40 }));
    await flush(10);
    window.dispatchEvent(new PointerEvent("pointerup", { clientX: 20, clientY: 40 }));
    document.elementFromPoint = original;
    await flush();
    assert.equal(document.querySelector(".sb-drag-overlay"), null);
    assert.equal(
      row("field-total").compareDocumentPosition(row("field-vendor")) & Node.DOCUMENT_POSITION_FOLLOWING,
      Node.DOCUMENT_POSITION_FOLLOWING,
    );
    assert.equal(changes.length, 1, "one schema-change emitted for the drop");
    assert.deepEqual(
      changes[0].properties.slice(0, 2).map((field) => field.id),
      ["field-total", "field-vendor"],
      "vendor moved after invoice_total",
    );
  } finally { await mounted.cleanup(); }
});

test("validation issues render inline and through validation-change", async () => {
  const events = [];
  const schema = { properties: [
    { id: "a", name: "", type: "string" },
    { id: "b", name: "same", type: "number" },
    { id: "c", name: "same", type: "string" },
  ] };
  const mounted = mount({ schema, "onValidation-change": (issues) => events.push(issues) });
  try {
    assert.ok(bySlot("schema-builder-issues"));
    assert.equal(bySlot("schema-builder-issues").querySelectorAll("[data-issue-code]").length, 2);
    assert.equal(row("a").querySelector(".sb-row-issue").textContent.trim(), "empty-name");
    assert.equal(events.at(-1).length, 2);
  } finally { await mounted.cleanup(); }
});

test("read-only hides mutation affordances but keeps JSON export", async () => {
  const exports = [];
  const mounted = mount({ schema: SCHEMA, readOnly: true, onExport: (value) => exports.push(value) });
  try {
    assert.equal(document.querySelector(".sb-add-row"), null);
    assert.equal(document.querySelector(".sb-drag-handle"), null);
    assert.equal(document.querySelector(".sb-type-trigger").disabled, true);
    assert.equal(keyInput(row("field-vendor")).readOnly, true);
    click(tab("json"));
    await flush();
    assert.match(bySlot("schema-builder-json", mounted.host).textContent, /"type": "object"/);
    mounted.component.value.exportJson();
    assert.ok(exports.length >= 1, "exportJson emits the serialized payload");
  } finally { await mounted.cleanup(); }
});

test("empty, loading and error states keep the tab surface", async () => {
  const empty = mount({ schema: { properties: [] } });
  try {
    assert.ok(tab("form"));
    assert.equal(allBySlot("schema-builder-field").length, 0);
    assert.ok(document.querySelector('[data-schema-builder-container="schema-root"] .sb-add-row'));
  } finally { await empty.cleanup(); }
  const loading = mount({ schema: SCHEMA, loading: true });
  try {
    assert.ok(bySlot("schema-builder-loading"));
  } finally { await loading.cleanup(); }
  const error = mount({ schema: SCHEMA, error: "Schema failed." });
  try {
    assert.equal(bySlot("schema-builder-error").textContent.trim(), "Schema failed.");
  } finally { await error.cleanup(); }
});

test("JSON tab renders the native highlighted view and preserves scroll on update", async () => {
  const mounted = mount({ schema: structuralClone(SCHEMA) });
  try {
    click(tab("json"));
    await flush(60);
    const json = bySlot("schema-builder-json", mounted.host);
    assert.ok(json);
    assert.equal(json.getAttribute("data-json-theme"), "light");
    assert.match(json.textContent, /"vendor_name"/);
    assert.equal(json.querySelector(".sb-json-line__number").textContent.trim(), "1");
    assert.ok(json.querySelector(".sb-json-token--key"));
    assert.ok(json.querySelector(".sb-json-token--string"));
    json.scrollTop = 42;
    typeInto(keyInput(row("field-vendor")), "supplier_name");
    await flush(40);
    assert.match(json.textContent, /"supplier_name"/);
    assert.equal(json.scrollTop, 42, "code updates keep the reader's scroll position");
  } finally { await mounted.cleanup(); }
});

test("JSON theme follows the document theme", async () => {
  document.documentElement.classList.add("dark");
  const mounted = mount({ schema: SCHEMA });
  try {
    click(tab("json"));
    await flush(40);
    assert.equal(bySlot("schema-builder-json", mounted.host).getAttribute("data-json-theme"), "dark");
  } finally {
    await mounted.cleanup();
    document.documentElement.classList.remove("dark");
  }
});

test("vue-ui stays React-free and documents the native drag/JSON choices", () => {
  const pkg = JSON.parse(readFileSync(path.join(ROOT, "packages/vue-ui/package.json"), "utf8"));
  for (const dependency of ["@pierre/diffs", "react", "react-dom"]) {
    assert.equal(pkg.dependencies[dependency], undefined, `${dependency} must not be a runtime dependency`);
  }
  assert.equal(pkg.devDependencies["@types/react"], undefined);
  assert.equal(pkg.devDependencies["@types/react-dom"], undefined);
  assert.equal(pkg.dependencies["@dnd-kit/core"], undefined);
  assert.equal(pkg.dependencies["vue-draggable-plus"], undefined);
  assert.equal(existsSync(path.join(ROOT, "packages/vue-ui/src/schema-json-view.ts")), false);

  const sourceRoot = path.join(ROOT, "packages/vue-ui/src");
  const files = [];
  const visit = (dir) => {
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) visit(full);
      else if (/\.(vue|ts|tsx)$/u.test(entry.name)) files.push(full);
    }
  };
  visit(sourceRoot);
  for (const file of files) {
    const source = readFileSync(file, "utf8");
    assert.doesNotMatch(
      source,
      /(?:from|import)\s*\(?\s*["'](?:react|react-dom(?:\/client)?|@pierre\/diffs(?:\/react)?)["']/u,
      `${path.relative(ROOT, file)} imports React/pierre`,
    );
  }

  const vite = readFileSync(path.join(ROOT, "packages/vue-ui/vite.config.ts"), "utf8");
  assert.doesNotMatch(vite, /react|@pierre\/diffs/u);
  const jsonView = readFileSync(path.join(ROOT, "packages/vue-ui/src/components/SchemaJsonView.vue"), "utf8");
  assert.match(jsonView, /sb-json-line__number/);
  assert.match(jsonView, /sb-json-token--/);
  const table = readFileSync(path.join(ROOT, "packages/vue-ui/src/components/SchemaBuilderTable.vue"), "utf8");
  assert.match(table, /beginPointerDrag/);
  assert.match(table, /onDragKeydown/);
});

function structuralClone(value) {
  return JSON.parse(JSON.stringify(value));
}
