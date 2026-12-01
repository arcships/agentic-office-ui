import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";

import { createTsModuleLoader } from "./ts-source-loader.mjs";

const requireFromPptxCore = createRequire(
  new URL("../../packages/pptx-core/package.json", import.meta.url),
);
const requireFromRoot = createRequire(new URL("../../package.json", import.meta.url));
const { strFromU8, unzipSync } = await import(
  new URL(`file://${requireFromPptxCore.resolve("fflate")}`).href
);
const { Window } = requireFromRoot("happy-dom");
const typescript = requireFromPptxCore("typescript");
const loadSource = createTsModuleLoader(
  new URL("../../packages/pptx-core/src/", import.meta.url),
  typescript,
);
const smartart = await import(loadSource("smartart/index.ts"));
const render = await import(loadSource("browser/smartart-render.ts"));

function loadFixtureSource(name) {
  const archive = unzipSync(new Uint8Array(readFileSync(
    new URL(`../../tools/extend-reference/public/fixtures/${name}.pptx`, import.meta.url),
  )));
  const text = (path) => strFromU8(archive[path]);
  const diagramParts = new Map();
  for (const [path, bytes] of Object.entries(archive)) {
    if (/^ppt\/diagrams\/[^/]+\.xml$/u.test(path)) diagramParts.set(path, strFromU8(bytes));
  }
  return {
    slidePath: "ppt/slides/slide2.xml",
    slideXml: text("ppt/slides/slide2.xml"),
    slideRelsXml: text("ppt/slides/_rels/slide2.xml.rels"),
    diagramParts,
  };
}

function dom() {
  const window = new Window();
  const document = window.document;
  const root = document.createElement("div");
  const group = document.createElement("div");
  group.dataset.pptxNodeId = "5";
  group.dataset.pptxNodeType = "group";
  root.appendChild(group);
  document.body.appendChild(root);
  return { window, document, root, group };
}

test("SmartArt renderer replaces the pinned group with a centered three-box row", () => {
  const source = loadFixtureSource("smartart-process");
  const models = smartart.buildPptxSmartArtModels(source);
  const { root, group } = dom();
  render.applyPptxSmartArt(root, models, source.slidePath);

  assert.equal(group.dataset.pptxSmartart, "row");
  assert.equal(group.dataset.pptxSmartartSource, "data");
  assert.equal(group.dataset.pptxSmartartLabel, "Plan 设计 Deliver");
  const boxes = [...group.querySelectorAll(".pptx-smartart__box")];
  assert.equal(boxes.length, 3);
  assert.deepEqual(boxes.map((box) => box.textContent.trim()), ["Plan", "设计", "Deliver"]);
  assert.deepEqual(boxes.map((box) => box.dataset.pptxSmartartNode), ["0", "1", "2"]);
  assert.deepEqual(boxes.map((box) => box.dataset.pptxSmartartModelId), ["1", "2", "3"]);
  assert.equal(boxes[0].style.left, "6.299213px");
  assert.equal(boxes[0].style.top, "6.299213px");
  assert.ok(Math.abs(Number.parseFloat(boxes[0].style.width) - 238.670) < 0.001);
  assert.ok(Math.abs(Number.parseFloat(boxes[0].style.height) - 113.386) < 0.001);
  assert.match(boxes[0].getAttribute("style"), /background: #E8EEF8/u);
  assert.match(boxes[0].getAttribute("style"), /border: 1px solid #5273A8/u);
  assert.match(boxes[0].getAttribute("style"), /border-radius: 10%/u);
  assert.match(boxes[0].getAttribute("style"), /text-align: center/u);
  const text = boxes[0].querySelector("[data-pptx-text-body]");
  assert.match(text.getAttribute("style"), /text-align: center/u);
  assert.match(boxes[0].querySelector("span").getAttribute("style"), /font-size: 13.6px/u);
  assert.match(boxes[0].querySelector("span").getAttribute("style"), /Arial/u);
});

test("SmartArt renderer keeps the pinned drawing when the model source is drawing", () => {
  const source = loadFixtureSource("smartart-process");
  source.diagramParts.delete("ppt/diagrams/data1.xml");
  const models = smartart.buildPptxSmartArtModels(source);
  assert.equal(models[0].status, "drawing");
  const { root, group } = dom();
  const drawing = group.ownerDocument.createElement("span");
  drawing.textContent = "authored drawing";
  group.appendChild(drawing);
  render.applyPptxSmartArt(root, models, source.slidePath);
  assert.equal(group.textContent, "authored drawing");
  assert.equal(group.dataset.pptxSmartart, "drawing");
});

test("SmartArt renderer shows a labelled placeholder instead of a blank", () => {
  const source = loadFixtureSource("smartart-process");
  source.diagramParts.delete("ppt/diagrams/data1.xml");
  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  const models = smartart.buildPptxSmartArtModels(source);
  assert.equal(models[0].status, "placeholder");
  const { root, group } = dom();
  render.applyPptxSmartArt(root, models, source.slidePath);
  const placeholder = group.querySelector(".pptx-smartart__placeholder");
  assert.ok(placeholder);
  assert.equal(placeholder.textContent, "SmartArt");
  assert.equal(group.dataset.pptxSmartart, "placeholder");
  assert.equal(group.dataset.pptxSmartartReason, "missing-data");
  assert.equal(group.getAttribute("aria-label"), "SmartArt");
});

test("SmartArt renderer creates the frame host when the renderer has no group", () => {
  const source = loadFixtureSource("smartart-process");
  const models = smartart.buildPptxSmartArtModels(source);
  const { root } = dom();
  root.replaceChildren();
  render.applyPptxSmartArt(root, models, source.slidePath);
  const host = root.querySelector('[data-pptx-node-id="5"]');
  assert.ok(host);
  assert.equal(host.dataset.pptxNodeType, "group");
  assert.equal(host.dataset.pptxPartPath, source.slidePath);
  assert.equal(host.dataset.pptxSmartart, "row");
  assert.equal(host.querySelectorAll(".pptx-smartart__box").length, 3);
  assert.equal(host.style.left, "96px");
  assert.ok(Math.abs(Number.parseFloat(host.style.width) - 734.908136) < 0.001);
});

test("SmartArt renderer maps the host object identity and exposes node order", () => {
  const source = loadFixtureSource("smartart-drawing-complete");
  const models = smartart.buildPptxSmartArtModels(source);
  const { root, group } = dom();
  group.dataset.pptxObjectKey = "ppt/slides/slide2.xml|slide|shape:5";
  render.applyPptxSmartArt(root, models, source.slidePath);
  assert.equal(group.dataset.pptxObjectKey, "ppt/slides/slide2.xml|slide|shape:5");
  assert.equal(group.querySelectorAll(".pptx-smartart__box").length, 3);
});
