import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";

import { createTsModuleLoader } from "./ts-source-loader.mjs";

const requireFromPptxCore = createRequire(
  new URL("../../packages/pptx-core/package.json", import.meta.url),
);
const { strFromU8, unzipSync } = await import(
  new URL(`file://${requireFromPptxCore.resolve("fflate")}`).href
);
const typescript = requireFromPptxCore("typescript");
const loadSource = createTsModuleLoader(
  new URL("../../packages/pptx-core/src/", import.meta.url),
  typescript,
);
const smartart = await import(loadSource("smartart/index.ts"));

const FIXTURES = new URL("../../tools/extend-reference/public/fixtures/", import.meta.url);

function loadFixture(name) {
  const archive = unzipSync(new Uint8Array(readFileSync(new URL(`${name}.pptx`, FIXTURES))));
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

function loadDeckStructure() {
  const archive = unzipSync(new Uint8Array(readFileSync(
    new URL("../../apps/demo/public/samples/deck-structure.pptx", import.meta.url),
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

const SMARTART_NS = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

function dataModelXml(points) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel ${SMARTART_NS}><dgm:ptLst><dgm:pt modelId="0" type="doc"><dgm:t><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>
${points.join("\n")}
</dgm:ptLst></dgm:dataModel>`;
}

function loadMultiDiagramSource() {
  const source = loadDeckStructure();
  const frame = source.slideXml.match(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/u)?.[0];
  assert.ok(frame, "fixture has a SmartArt graphicFrame");
  const secondFrame = frame
    .replace('<p:cNvPr id="5" name="SmartArt Fixture"/>', '<p:cNvPr id="6" name="SmartArt Second"/>')
    .replace('<a:off x="914400"', '<a:off x="457200"')
    .replace('r:dm="rIdDgmData"', 'r:dm="rIdDgmData2"');
  source.slideXml = source.slideXml.replace(frame, `${frame}${secondFrame}`);
  source.slideRelsXml = source.slideRelsXml.replace(
    "</Relationships>",
    '<Relationship Id="rIdDgmData2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data2.xml"/></Relationships>',
  );
  source.diagramParts.set("ppt/diagrams/data2.xml", dataModelXml([
    '<dgm:pt modelId="alpha"><dgm:t><a:p><a:r><a:t>Alpha</a:t></a:r></a:p></dgm:t></dgm:pt>',
    '<dgm:pt modelId="beta"><dgm:t><a:p><a:r><a:t>Beta</a:t></a:r></a:p></dgm:t></dgm:pt>',
    '<dgm:pt modelId="gamma"><dgm:t><a:p><a:r><a:t>Gamma</a:t></a:r></a:p></dgm:t></dgm:pt>',
  ]));
  return source;
}

function approx(actual, expected, epsilon = 0.1) {
  assert.ok(Math.abs(actual - expected) <= epsilon, `${actual} !~ ${expected}`);
}

function assertReferenceRow(model, { slideX = 240 } = {}) {
  assert.equal(model.status, "row");
  assert.equal(model.source, "data");
  assert.deepEqual(model.nodes.map((node) => node.text), ["Plan", "设计", "Deliver"]);
  assert.equal(model.label, "Plan 设计 Deliver");
  approx(model.frame.x, 96);
  approx(model.frame.y, 388.4514);
  approx(model.frame.width, 734.9081);
  approx(model.frame.height, 125.9843);
  assert.equal(model.boxes.length, 3);
  for (const [index, box] of model.boxes.entries()) {
    approx(box.width, 238.65625);
    approx(box.height, 113.359375);
    approx(box.y, 394.734375);
    approx(slideX + box.x, [342.296875, 584.109375, 825.921875][index] + (slideX - 240));
    assert.equal(box.nodeIndex, index);
  }
  assert.equal(model.layout.responsive, "none");
  assert.equal(model.layout.clip, "viewport");
  assert.equal(model.layout.overflow, "placeholder");
}

test("SmartArt row matches the reference geometry and text order", () => {
  const model = smartart.buildPptxSmartArtModels(loadDeckStructure())[0];
  assertReferenceRow(model);
  assert.equal(model.nodes[0].runs[0].text, "Plan");
  assert.equal(model.nodes[1].runs[0].text, "设计");
  assert.equal(model.nodes[1].runs[0].language, "zh-CN");
  assert.equal(model.nodes[1].runs[0].typeface, "Microsoft YaHei");
  assert.equal(model.nodes[2].runs[0].text, "Deliver");
  assert.deepEqual(model.nodes.map((node) => node.modelId), ["1", "2", "3"]);
  assert.equal(smartart.PPTX_SMARTART_FALLBACK_STYLE.textAlign, "center");
  assert.equal(smartart.PPTX_SMARTART_FALLBACK_STYLE.fill, "#E8EEF8");
  assert.equal(smartart.PPTX_SMARTART_FALLBACK_STYLE.borderColor, "#5273A8");
  assert.equal(smartart.PPTX_SMARTART_FALLBACK_STYLE.borderWidth, 1);
  assert.equal(smartart.PPTX_SMARTART_FALLBACK_STYLE.textColor, "#172033");
  assert.equal(smartart.PPTX_SMARTART_FALLBACK_STYLE.fontSizePx, 13.6);
  assert.match(smartart.PPTX_SMARTART_FALLBACK_STYLE.fontFamily, /Segoe UI Symbol/u);
  assert.match(smartart.PPTX_SMARTART_FALLBACK_STYLE.cjkFontFamily, /Noto Sans CJK SC/u);
});

test("SmartArt row is unchanged at the 390 clip origin", () => {
  const model = smartart.buildPptxSmartArtModels(loadDeckStructure())[0];
  // The 390 viewport clips the 960px slide at x=41; the model never rescales.
  assertReferenceRow(model, { slideX: 41 });
  assert.equal(model.layout.responsive, "none");
  assert.equal(model.layout.clip, "viewport");
});

for (const fixture of ["smartart-process", "smartart-list", "smartart-cycle", "smartart-hierarchy"]) {
  test(`SmartArt ${fixture} flattens to the same three-box row`, () => {
    const model = smartart.buildPptxSmartArtModels(loadFixture(fixture))[0];
    assertReferenceRow(model);
  });
}

test("SmartArt drawing-complete fixture still prefers semantic data", () => {
  const model = smartart.buildPptxSmartArtModels(loadFixture("smartart-drawing-complete"))[0];
  assertReferenceRow(model);
});

test("SmartArt over three points is an explicit labelled overflow placeholder", () => {
  const source = loadDeckStructure();
  source.diagramParts.set("ppt/diagrams/data1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>
<dgm:pt modelId="0" type="doc"><dgm:t><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="1"><dgm:t><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="2"><dgm:t><a:p><a:r><a:t>Design</a:t></a:r></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="3"><dgm:t><a:p><a:r><a:t>Deliver</a:t></a:r></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="4"><dgm:t><a:p><a:r><a:t>Operate</a:t></a:r></a:p></dgm:t></dgm:pt>
</dgm:ptLst></dgm:dataModel>`);
  const model = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(model.status, "placeholder");
  assert.equal(model.reason, "overflow");
  assert.equal(model.source, "data");
  assert.equal(model.boxes.length, 0);
  assert.equal(model.nodes.length, 4);
  assert.equal(model.label, "Plan Design Deliver Operate");
  assert.equal(model.placeholderLabel, "SmartArt: 4 nodes");
});

test("SmartArt missing xfrm is a labelled missing-frame placeholder", () => {
  const source = loadDeckStructure();
  source.slideXml = source.slideXml.replace(/<p:xfrm>[\s\S]*?<\/p:xfrm>/u, "");
  const model = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(model.status, "placeholder");
  assert.equal(model.reason, "missing-frame");
  assert.equal(model.source, "data");
  assert.deepEqual(model.frame, { x: 0, y: 0, width: 0, height: 0 });
  assert.equal(model.boxes.length, 0);
  assert.equal(model.nodes.length, 3);
  assert.equal(model.label, "Plan 设计 Deliver");
  assert.equal(model.placeholderLabel, "SmartArt");
});

test("SmartArt multiple diagrams keep document order and frame ids", () => {
  const models = smartart.buildPptxSmartArtModels(loadMultiDiagramSource());
  assert.equal(models.length, 2);
  assert.deepEqual(models.map((model) => model.shapeId), ["5", "6"]);
  assert.deepEqual(models.map((model) => model.name), ["SmartArt Fixture", "SmartArt Second"]);
  assert.deepEqual(models[0].nodes.map((node) => node.text), ["Plan", "设计", "Deliver"]);
  assert.deepEqual(models[1].nodes.map((node) => node.text), ["Alpha", "Beta", "Gamma"]);
  assert.deepEqual(models[1].nodes.map((node) => node.modelId), ["alpha", "beta", "gamma"]);
  approx(models[0].frame.x, 96);
  approx(models[1].frame.x, 48);
  assert.equal(models[0].boxes.length, 3);
  assert.equal(models[1].boxes.length, 3);
});

test("SmartArt keeps a:br, multi-paragraph and a:fld runs in order", () => {
  const source = loadDeckStructure();
  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  source.diagramParts.set("ppt/diagrams/data1.xml", dataModelXml([
    '<dgm:pt modelId="p1"><dgm:t><a:p><a:r><a:rPr lang="en-US" b="1"/><a:t>Line 1</a:t></a:r><a:br/><a:r><a:t>Line 2</a:t></a:r></a:p><a:p><a:fld><a:rPr lang="zh-CN"/><a:t>字段</a:t></a:fld></a:p></dgm:t></dgm:pt>',
  ]));
  const model = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(model.status, "row");
  assert.equal(model.nodes[0].text, "Line 1\nLine 2\n字段");
  assert.deepEqual(model.nodes[0].runs.map((run) => run.text), ["Line 1", "Line 2", "字段"]);
  assert.equal(model.nodes[0].runs[0].bold, true);
  assert.equal(model.nodes[0].runs[0].language, "en-US");
  assert.equal(model.nodes[0].runs[2].language, "zh-CN");
});

test("SmartArt maxDiagramsPerSlide and run budgets are explicit placeholders", () => {
  const diagrams = smartart.buildPptxSmartArtModels({
    ...loadMultiDiagramSource(),
    limits: { maxDiagramsPerSlide: 1 },
  });
  assert.equal(diagrams.length, 2);
  assert.equal(diagrams[0].status, "row");
  assert.equal(diagrams[1].status, "placeholder");
  assert.equal(diagrams[1].reason, "budget");
  assert.equal(diagrams[1].source, "none");
  assert.equal(diagrams[1].boxes.length, 0);
  assert.equal(diagrams[1].placeholderLabel, "SmartArt");

  const source = loadDeckStructure();
  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  source.diagramParts.set("ppt/diagrams/data1.xml", dataModelXml([
    '<dgm:pt modelId="1"><dgm:t><a:p><a:r><a:t>One</a:t></a:r><a:r><a:t>Two</a:t></a:r></a:p></dgm:t></dgm:pt>',
  ]));
  const runs = smartart.buildPptxSmartArtModels({ ...source, limits: { maxRunsPerPoint: 1 } })[0];
  assert.equal(runs.status, "placeholder");
  assert.equal(runs.reason, "budget");
});

test("SmartArt malformed data falls back to drawing only when the drawing has shapes", () => {
  const source = loadDeckStructure();
  source.diagramParts.set("ppt/diagrams/data1.xml", "<dgm:dataModel><broken></dgm:dataModel>");
  const drawingModel = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(drawingModel.status, "drawing");
  assert.equal(drawingModel.reason, "malformed-data");
  assert.equal(drawingModel.source, "drawing");
  assert.equal(drawingModel.boxes.length, 0);

  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  const placeholder = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(placeholder.status, "placeholder");
  assert.equal(placeholder.reason, "malformed-data");
  assert.equal(placeholder.placeholderLabel, "SmartArt");
});

test("SmartArt missing data and no drawing is a labelled placeholder", () => {
  const source = loadDeckStructure();
  source.diagramParts.delete("ppt/diagrams/data1.xml");
  const drawing = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(drawing.status, "drawing");
  assert.equal(drawing.reason, "missing-data");
  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  const model = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(model.status, "placeholder");
  assert.equal(model.reason, "missing-data");
  assert.equal(model.label, "SmartArt");
  assert.equal(model.placeholderLabel, "SmartArt");
});

test("SmartArt points without text use a labelled no-text placeholder", () => {
  const source = loadDeckStructure();
  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  source.diagramParts.set("ppt/diagrams/data1.xml", `<?xml version="1.0" encoding="UTF-8"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>
<dgm:pt modelId="0" type="doc"/>
<dgm:pt modelId="1"><dgm:t><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="2"><dgm:t><a:p><a:r><a:t> </a:t></a:r></a:p></dgm:t></dgm:pt>
</dgm:ptLst></dgm:dataModel>`);
  const model = smartart.buildPptxSmartArtModels(source)[0];
  assert.equal(model.status, "placeholder");
  assert.equal(model.reason, "no-text");
  assert.equal(model.placeholderLabel, "SmartArt");
});

test("SmartArt budgets and determinism are explicit", () => {
  const source = loadDeckStructure();
  source.diagramParts.delete("ppt/diagrams/drawing1.xml");
  const point = (index) => `<dgm:pt modelId="${index}"><dgm:t><a:p><a:r><a:t>Node ${index}</a:t></a:r></a:p></dgm:t></dgm:pt>`;
  source.diagramParts.set("ppt/diagrams/data1.xml", `<?xml version="1.0"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>
<dgm:pt modelId="0" type="doc"/>
${[1, 2, 3, 4].map(point).join("")}
</dgm:ptLst></dgm:dataModel>`);
  const budget = smartart.buildPptxSmartArtModels({
    ...source,
    limits: { maxPoints: 3 },
  })[0];
  assert.equal(budget.status, "placeholder");
  assert.equal(budget.reason, "budget");

  const first = smartart.buildPptxSmartArtModels(loadDeckStructure());
  const second = smartart.buildPptxSmartArtModels(loadDeckStructure());
  assert.deepEqual(first, second);
  assert.equal(Object.isFrozen(first), true);
  assert.equal(Object.isFrozen(first[0]), true);
  assert.equal(Object.isFrozen(first[0].nodes), true);
  assert.equal(Object.isFrozen(first[0].boxes), true);
});

test("SmartArt model sources stay browser-free", () => {
  for (const file of ["smartart/xml.ts", "smartart/model.ts", "smartart/types.ts", "smartart/index.ts"]) {
    const source = readFileSync(
      new URL(`../../packages/pptx-core/src/${file}`, import.meta.url),
      "utf8",
    ).replace(/\/\*[\s\S]*?\*\//gu, "").replace(/\/\/.*$/gmu, "");
    assert.doesNotMatch(source, /(?:new DOMParser|\bdocument\.|\bwindow\.|\bHTMLElement\b)/u, file);
  }
});

test("SmartArt part paths resolve relative to the slide", () => {
  assert.equal(
    smartart.resolvePptxPartPath("ppt/slides/slide2.xml", "../diagrams/data1.xml"),
    "ppt/diagrams/data1.xml",
  );
  assert.equal(
    smartart.resolvePptxPartPath("ppt/slides/slide2.xml", "/ppt/diagrams/drawing1.xml"),
    "ppt/diagrams/drawing1.xml",
  );
  assert.equal(smartart.resolvePptxPartPath("ppt/slides/slide2.xml", "../../escape.xml"), undefined);
  assert.equal(smartart.resolvePptxPartPath("ppt/slides/slide2.xml", "https://example.test/a.xml"), undefined);
});
