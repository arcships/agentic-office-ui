// Issue #250 — PDF editor default shell.
//
// The route-parity gate proves the rendered pixels; this component contract
// keeps the Vue source honest without a browser: the editor ships the upstream
// docs default (annotate mode, both side panels closed) and the same toolbar /
// ribbon command inventory the pinned `pdf-editor.tsx` renders.

import assert from "node:assert/strict";
import test from "node:test";

import {
  findByTestId,
  importFromDemo,
  mount,
  textContent,
  vue,
  walk,
} from "./vue-test-renderer.mjs";

const { PdfEditor } = await importFromDemo("@arcships/vue-pdf");

if (globalThis.Document === undefined) globalThis.Document = class Document {};
if (globalThis.ShadowRoot === undefined) globalThis.ShadowRoot = class ShadowRoot {};

function withDocumentStub(t) {
  const original = globalThis.document;
  if (original === undefined) {
    globalThis.document = {
      addEventListener() {},
      removeEventListener() {},
    };
    t.after(() => { delete globalThis.document; });
  }
}

function withWindowStub(t, innerWidth) {
  const original = globalThis.window;
  globalThis.window = {
    innerWidth,
    location: { href: "http://localhost/", protocol: "http:", origin: "http://localhost" },
  };
  t.after(() => {
    if (original === undefined) delete globalThis.window;
    else globalThis.window = original;
  });
}

function labels(root) {
  return walk(root)
    .map((node) => node.props?.["aria-label"])
    .filter(Boolean);
}

function classes(node) {
  return String(node?.props?.class || "").split(/\s+/).filter(Boolean);
}

function findTab(root, title) {
  return walk(root).find(
    (node) =>
      classes(node).includes("office-ribbon__tab") &&
      textContent(node).trim() === title,
  );
}

test("PdfEditor ships the v2 GenOffice studio chrome", async (t) => {
  withDocumentStub(t);
  withWindowStub(t, 1440);
  const { root } = await mount(PdfEditor, {
    src: undefined,
    fileName: "attention-is-all-you-need.pdf",
    defaultMode: "annotate",
    defaultZoom: "fit-width",
  });

  const editor = findByTestId(root, "pdf-editor");
  assert.ok(editor, "the editor root must carry data-testid=pdf-editor");
  assert.equal(editor.props["data-slot"], "pdf-editor");
  assert.equal(editor.props["data-mode"], "annotate");
  assert.equal(editor.props["data-office-theme"], "light");

  const rootClasses = classes(editor);
  assert.ok(rootClasses.includes("pdf-editor"), "the editor root class is public");
});

test("PdfEditor opens both side panes on desktop and closes both on mobile", async (t) => {
  withDocumentStub(t);
  withWindowStub(t, 1440);
  const desktop = await mount(PdfEditor, {
    fileName: "attention-is-all-you-need.pdf",
    defaultMode: "annotate",
  });
  await vue.nextTick();

  const navPane = findByTestId(desktop.root, "office-nav-pane");
  const inspectorPane = findByTestId(desktop.root, "office-inspector-pane");
  assert.ok(navPane, "the left nav pane starts open on desktop");
  assert.ok(inspectorPane, "the right inspector pane starts open on desktop");

  const navTabs = walk(navPane)
    .filter((node) => classes(node).includes("office-nav-pane__tab"))
    .map((node) => textContent(node).trim());
  assert.deepEqual(navTabs, ["Pages", "Outline", "Annotations"]);

  const inspectorTabs = walk(inspectorPane)
    .filter((node) => classes(node).includes("office-inspector-pane__tab"))
    .map((node) => textContent(node).trim());
  assert.deepEqual(inspectorTabs, ["Properties", "Annotations"]);

  // Mobile (<= 640px) starts with both panes closed.
  globalThis.window.innerWidth = 390;
  const mobile = await mount(PdfEditor, {
    fileName: "attention-is-all-you-need.pdf",
    defaultMode: "annotate",
  });
  await vue.nextTick();
  assert.equal(
    findByTestId(mobile.root, "office-nav-pane"),
    undefined,
    "the left nav pane starts closed on mobile",
  );
  assert.equal(
    findByTestId(mobile.root, "office-inspector-pane"),
    undefined,
    "the right inspector pane starts closed on mobile",
  );
});

test("PdfEditor exposes airy Annotate groups and all drawing commands across tabs", async (t) => {
  withDocumentStub(t);
  withWindowStub(t, 1440);
  const { root } = await mount(PdfEditor, {
    fileName: "attention-is-all-you-need.pdf",
    defaultMode: "annotate",
  });
  await vue.nextTick();

  assert.ok(
    findByTestId(root, "office-ribbon"),
    "the v2 OfficeRibbon chrome is mounted",
  );
  assert.ok(
    walk(root).some((node) => node.props?.["data-slot"] === "ribbon-body"),
    "the ribbon body is part of the default chrome",
  );

  // Annotate tab has strictly 3 airy GenOffice groups.
  const annotateGroups = walk(root).filter(
    (node) => node.props?.["data-ribbon-group"],
  );
  assert.deepEqual(
    annotateGroups.map((node) => node.props["data-ribbon-group"]),
    ["mark", "forms-q", "export-q"],
  );

  const annotateLabels = labels(root);
  for (const label of [
    "Pages sidebar",
    "Download",
    "Undo",
    "Redo",
    "Details panel",
    "Highlight · Select text to highlight",
    "Pen · Draw freehand",
    "Sticky note · Click to add a note",
    "Rubber stamps",
    "Signature",
    "Redact · Select text or drag an area",
    "Text box · Click or drag to add text",
    "Region Select",
    "Rotate clockwise",
    "Print…",
  ]) {
    assert.ok(annotateLabels.includes(label), `missing Annotate/chrome command: ${label}`);
  }

  // No duplicate page/zoom/rotate clutter in top-right ribbon meta bar.
  const ribbon = findByTestId(root, "office-ribbon");
  const ribbonLabels = labels(ribbon);
  assert.equal(ribbonLabels.includes("Zoom out"), false, "zoom out lives in status bar, not ribbon");
  assert.equal(ribbonLabels.includes("Zoom in"), false, "zoom in lives in status bar, not ribbon");
  assert.equal(ribbonLabels.includes("More actions"), false, "more actions menu removed from ribbon meta");

  // Status bar shows Page X / Y exactly once (no duplicate Page 1 of 4 Page 1 of 4) and owns zoom controls.
  const statusBar = findByTestId(root, "pdf-editor-status-bar");
  assert.ok(statusBar, "status bar is mounted");
  const statusLabels = labels(statusBar);
  assert.ok(statusLabels.includes("Zoom out"), "status bar owns zoom out");
  assert.ok(statusLabels.includes("Zoom in"), "status bar owns zoom in");
  assert.equal(
    findByTestId(statusBar, "office-status-bar-page"),
    undefined,
    "status bar does not duplicate page readout alongside leftItems",
  );

  // Switch to Edit tab and verify all secondary drawing/annotation commands are present.
  const editTab = findTab(root, "Edit");
  assert.ok(editTab, "Edit tab is present");
  editTab.props.onClick();
  await vue.nextTick();
  const editLabels = labels(root);
  for (const label of [
    "Select",
    "Underline · Select text to underline",
    "Strikethrough · Select text to strike through",
    "Squiggly · Select text for a squiggly underline",
    "Highlighter pen · Draw a translucent highlighter stroke",
    "Callout · Drag to add a callout with a leader line",
    "Rectangle",
    "Ellipse",
    "Line",
    "Arrow",
    "Polyline · Click to add points, double-click to finish",
    "Polygon · Click to add points, double-click to finish",
    "Image · Click the page to place an image",
    "Link area · Drag to add a link rectangle",
    "Insert text mark · Select text to mark an insertion point",
    "Replace text mark · Select text to mark it for replacement",
    "Delete selected",
    "Comments",
    "Properties",
  ]) {
    assert.ok(editLabels.includes(label), `missing Edit tab command: ${label}`);
  }

  // Switch to Home tab and verify Search & navigation commands are present.
  const homeTab = findTab(root, "Home");
  assert.ok(homeTab, "Home tab is present");
  homeTab.props.onClick();
  await vue.nextTick();
  const homeLabels = labels(root);
  for (const label of ["Select", "Hand tool", "Search", "Rotate clockwise", "Zoom to area", "Capture area as image"]) {
    assert.ok(homeLabels.includes(label), `missing Home tab command: ${label}`);
  }
});

test("PdfEditor Forms uses Fill/Design and reveals form tools only in Design", async (t) => {
  withDocumentStub(t);
  withWindowStub(t, 1440);
  const { root } = await mount(PdfEditor, { defaultMode: "annotate" });
  const formsMode = findTab(root, "Forms");
  assert.ok(formsMode, "Forms mode is in the mode strip");
  formsMode.props.onClick();
  await vue.nextTick();

  const names = labels(root);
  assert.ok(names.includes("Fill"), "Fill entry is present");
  assert.ok(names.includes("Design"), "Design entry is present");
  assert.ok(names.includes("Form fields"), "Form fields entry is present");
  assert.equal(names.includes("Text field"), false, "form tools stay hidden while filling");

  const design = walk(root).find(
    (node) =>
      classes(node).includes("pdf-editor-form-mode__button") &&
      textContent(node).trim() === "Design",
  );
  assert.ok(design, "Design toggle button is rendered");
  design.props.onClick();
  await vue.nextTick();
  const designNames = labels(root);
  for (const name of ["Text field", "Checkbox", "Radio button", "Combobox", "Listbox"]) {
    assert.ok(designNames.includes(name), `design mode exposes ${name}`);
  }
});

test("PdfEditor comments and forms copy matches the upstream empty state", async () => {
  const i18n = await import(
    new URL("../../packages/office-interaction/src/i18n.ts", import.meta.url)
  );
  const en = i18n.officeMessagesEn.pdf.editor;
  assert.equal(en.panels.noComments, "No comments yet");
  assert.equal(
    en.panels.noCommentsDescription,
    "Annotations and notes you add to the document show up here.",
  );
  assert.equal(en.panels.formFields, "Form fields");
  assert.equal(en.panels.fill, "Fill");
  assert.equal(en.panels.design, "Design");
});

test("PdfEditor ribbon tab strip matches the GenOffice six-tab order", async (t) => {
  withDocumentStub(t);
  withWindowStub(t, 1440);
  const { root } = await mount(PdfEditor, { defaultMode: "annotate" });
  const tabLabels = walk(root)
    .filter((node) => classes(node).includes("office-ribbon__tab"))
    .map((node) => textContent(node).trim());
  assert.deepEqual(tabLabels, ["Home", "Annotate", "Edit", "Forms", "Redact", "Page"]);
});

test("PdfEditor wires dialog Escape/backdrop dismissal, search navigation, and removes dead import action", async (t) => {
  const { readFileSync } = await import("node:fs");
  const source = readFileSync(
    new URL("../../packages/vue-pdf/src/components/PdfEditor.vue", import.meta.url),
    "utf8",
  );
  assert.match(source, /document\.addEventListener\("keydown",\s*onDocumentKeydown\)/);
  assert.match(source, /document\.removeEventListener\("keydown",\s*onDocumentKeydown\)/);
  assert.match(source, /class="pdf-editor-dialog"[\s\S]*?@click\.self="dialog = null"/);
  assert.match(source, /class="pdf-editor-dialog__viewport"\s*@click\.self="dialog = null"/);
  assert.match(source, /@click="moveSearch\(-1\)"/);
  assert.match(source, /@click="moveSearch\(1\)"/);
  assert.match(source, /@click="void toggleFullscreen\(\)"/);
  assert.match(source, /@click="exportAnnotationsJson\(\)"/);
  assert.doesNotMatch(source, /ui\.menu\.importAnnotations/);
});
