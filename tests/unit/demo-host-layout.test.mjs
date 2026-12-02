import assert from "node:assert/strict";
import test from "node:test";
import { pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "../..");
const { isBareBlockRoute } = await import(
  pathToFileURL(path.join(root, "apps/demo/src/lib/host-layout.ts")).href
);

test("block demo routes are bare by default", () => {
  for (const route of ["/csv-viewer", "/file-system", "/schema-builder"]) {
    assert.equal(isBareBlockRoute(route, {}), true, `${route} is bare by default`);
  }
});

test("?demo=1 restores demo chrome on block routes", () => {
  for (const route of ["/csv-viewer", "/file-system", "/schema-builder"]) {
    assert.equal(
      isBareBlockRoute(route, { demo: "1" }),
      false,
      `${route}?demo=1 shows demo chrome`,
    );
  }
});

test("?bare=1 remains a no-op compatibility alias", () => {
  assert.equal(isBareBlockRoute("/csv-viewer", { bare: "1" }), true);
  assert.equal(isBareBlockRoute("/file-system", { bare: "0" }), true);
});

test("non-block routes keep the demo chrome", () => {
  for (const route of ["/", "/docx-viewer", "/xlsx-editor", "/file-components"]) {
    assert.equal(isBareBlockRoute(route, {}), false, `${route} keeps chrome`);
    assert.equal(isBareBlockRoute(route, { demo: "1" }), false);
  }
});
