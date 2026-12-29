import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

import {
  importFromDemo,
  mount,
  textContent,
  walk,
} from "./vue-test-renderer.mjs";

const { DocxParagraphHost, DocxViewer } = await importFromDemo("@arcships/vue-docx");
const { cloneDocModel, defaultStarterModel } = await importFromDemo("@arcships/docx-core");

function readSource(relativePath) {
  return readFileSync(new URL(relativePath, import.meta.url), "utf8");
}

test("DocxParagraphHost continuation slice keeps marginTop 0px and offsets inner wrapper", async () => {
  const paragraph = {
    type: "paragraph",
    style: { spacing: { beforeTwips: 210, afterTwips: 150 } },
    children: [{ type: "text", text: "Line one Line two Line three Line four" }],
  };

  const mounted = await mount(DocxParagraphHost, {
    paragraph,
    paragraphIndex: 3,
    lineRange: {
      startLineIndex: 2,
      endLineIndex: 4,
      totalLineCount: 4,
      lineHeightPx: 20,
    },
  });

  try {
    const host = walk(mounted.root).find(
      (candidate) => candidate.props?.["data-testid"] === "editor-paragraph",
    );
    assert.ok(host, "paragraph host should render");
    assert.equal(host.props.style.marginTop, "0px");
    assert.equal(host.props.style.marginBottom, "10px");
    assert.equal(host.props.style.height, "50px");
    assert.equal(host.props.style.overflow, "hidden");
    const html = String(host.props.innerHTML ?? "");
    assert.match(html, /^<div data-docx-line-slice="true" style="margin-top:-40px">/);
  } finally {
    mounted.app.unmount();
  }
});

test("DocxParagraphHost editable continuation slice uses clip overflow and flow-root", async () => {
  const paragraph = {
    type: "paragraph",
    style: { spacing: { beforeTwips: 180, afterTwips: 120 } },
    children: [{ type: "text", text: "Editable continuation line" }],
  };

  const mounted = await mount(DocxParagraphHost, {
    paragraph,
    paragraphIndex: 1,
    editable: true,
    lineRange: {
      startLineIndex: 1,
      endLineIndex: 2,
      totalLineCount: 3,
      lineHeightPx: 18,
    },
  });

  try {
    const host = walk(mounted.root).find(
      (candidate) => candidate.props?.["data-testid"] === "editor-paragraph",
    );
    assert.ok(host, "editable paragraph host should render");
    assert.equal(host.props.style.marginTop, "0px");
    assert.equal(host.props.style.marginBottom, "0px");
    assert.equal(host.props.style.height, "18px");
    assert.equal(host.props.style.overflow, "clip");
    assert.equal(host.props.style.display, "flow-root");
    assert.match(
      String(host.props.innerHTML ?? ""),
      /^<div data-docx-line-slice="true" style="margin-top:-18px">/,
    );
  } finally {
    mounted.app.unmount();
  }
});

test("DocxParagraphHost first slice keeps top spacing without inner line-slice wrapper", async () => {
  const paragraph = {
    type: "paragraph",
    style: { spacing: { beforeTwips: 210, afterTwips: 150 } },
    children: [{ type: "text", text: "First slice paragraph" }],
  };

  const mounted = await mount(DocxParagraphHost, {
    paragraph,
    paragraphIndex: 0,
    lineRange: {
      startLineIndex: 0,
      endLineIndex: 2,
      totalLineCount: 4,
      lineHeightPx: 20,
    },
  });

  try {
    const host = walk(mounted.root).find(
      (candidate) => candidate.props?.["data-testid"] === "editor-paragraph",
    );
    assert.ok(host, "paragraph host should render");
    assert.equal(host.props.style.marginTop, "14px");
    assert.equal(host.props.style.marginBottom, "0px");
    assert.equal(host.props.style.height, "54px");
    assert.equal(host.props.style.overflow, "hidden");
    assert.doesNotMatch(String(host.props.innerHTML ?? ""), /data-docx-line-slice/);
  } finally {
    mounted.app.unmount();
  }
});

test("DocxViewer mounts DocxHorizontalRuler with tick 0..15 and high-contrast margin shading", async () => {
  const model = cloneDocModel(defaultStarterModel);
  model.nodes = [
    { type: "paragraph", children: [{ type: "text", text: "Hello world" }] },
  ];

  const mounted = await mount(DocxViewer, {
    model,
    locale: "zh-CN",
    showRuler: true,
    defaultThumbnailsOpen: false,
  });

  try {
    const labels = walk(mounted.root)
      .filter((node) => String(node.props?.class ?? "").includes("docx-horizontal-ruler__label"))
      .map((node) => textContent(node).trim());
    assert.equal(labels.length, 16);
    assert.equal(labels[0], "0");
    assert.equal(labels[15], "15");
    const track = walk(mounted.root).find(
      (node) => node.props?.["data-testid"] === "docx-horizontal-ruler-track",
    );
    assert.ok(track);
    assert.match(String(track.props.style.background), /--office-ruler-margin-bg/);
  } finally {
    mounted.app.unmount();
  }
});

test("DocxViewer and DocxEditor use noOutline, units, and 1220px inspector threshold", () => {
  const viewerSrc = readSource("../../packages/vue-docx/src/components/DocxViewer.vue");
  assert.match(viewerSrc, /m\.common\.chrome\.noOutline/);
  assert.doesNotMatch(viewerSrc, /m\.common\.chrome\.emptyDescription/);
  assert.match(viewerSrc, /wordsUnit/);
  assert.match(viewerSrc, /blocksUnit/);

  const editorSrc = readSource("../../packages/vue-docx/src/components/DocxEditor.vue");
  assert.match(editorSrc, /m\.common\.chrome\.noOutline/);
  assert.doesNotMatch(editorSrc, /m\.common\.chrome\.emptyDescription/);
  assert.match(editorSrc, /const isWideDesktop = containerWidth\.value > 1220/);
  assert.match(editorSrc, /inspectorOpen\.value = isWideDesktop/);

  const rulerSrc = readSource("../../packages/vue-docx/src/components/DocxHorizontalRuler.vue");
  assert.match(rulerSrc, /resizeObserver\.observe\(matchedPage\)/);

  const statusBarSrc = readSource("../../apps/demo/src/refine-compare/RefinedStatusBar.vue");
  assert.match(statusBarSrc, /padding:\s*0\s+14px;/);
  assert.match(statusBarSrc, /hasListener\("onResetZoom", "onReset-zoom"\)/);

  const compareSceneSrc = readSource("../../apps/demo/src/refine-compare/scenes/CompareDocxScene.vue");
  assert.match(compareSceneSrc, /getComputedStyle\(matchedPage\)/);
  assert.doesNotMatch(compareSceneSrc, /padding:\s*0\s+11\.7%/);
});
