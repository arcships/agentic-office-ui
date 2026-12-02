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

function labels(root) {
  return walk(root)
    .map((node) => node.props?.["aria-label"])
    .filter(Boolean);
}

function classes(node) {
  return String(node?.props?.class || "").split(/\s+/).filter(Boolean);
}

test("PdfEditor ships the upstream docs default chrome", async (t) => {
  withDocumentStub(t);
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

test("PdfEditor renders the toolbar, ribbon and no side panels by default", async (t) => {
  withDocumentStub(t);
  const { root } = await mount(PdfEditor, {
    fileName: "attention-is-all-you-need.pdf",
    defaultMode: "annotate",
  });

  assert.ok(
    walk(root).some((node) => node.props?.["data-slot"] === "pdf-editor-toolbar"),
    "the 48px toolbar is part of the default chrome",
  );
  assert.ok(
    walk(root).some((node) => node.props?.["data-slot"] === "pdf-editor-ribbon"),
    "the ribbon is part of the default chrome",
  );
  const names = labels(root);
  for (const label of [
    "Pages sidebar",
    "Undo",
    "Redo",
    "Zoom out",
    "Zoom in",
    "Search",
    "Details panel",
    "Download",
    "More actions",
    "Select",
    "Highlight · Select text to highlight",
    "Underline · Select text to underline",
    "Strikethrough · Select text to strike through",
    "Squiggly · Select text for a squiggly underline",
    "Pen · Draw freehand",
    "Highlighter pen · Draw a translucent highlighter stroke",
    "Text box · Click or drag to add text",
    "Callout · Drag to add a callout with a leader line",
    "Sticky note · Click to add a note",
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
    "Rubber stamps",
    "Comments",
    "Properties",
  ]) {
    assert.ok(names.includes(label), `missing toolbar/ribbon command: ${label}`);
  }

  assert.equal(
    walk(root).some((node) => node.props?.["data-slot"] === "pdf-editor-left-panel"),
    false,
    "the left panel starts closed",
  );
  assert.equal(
    walk(root).some((node) => node.props?.["data-slot"] === "pdf-editor-right-panel"),
    false,
    "the right panel starts closed",
  );
  assert.match(textContent(root), /Page/, "the page control uses the upstream label");
});

test("PdfEditor Forms uses Fill/Design and reveals form tools only in Design", async (t) => {
  withDocumentStub(t);
  const { root } = await mount(PdfEditor, { defaultMode: "annotate" });
  const formsMode = walk(root).find(
    (node) =>
      classes(node).includes("pdf-editor-mode__button") &&
      textContent(node).trim() === "Forms",
  );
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

test("PdfEditor mode switch keeps the upstream five modes and order", async (t) => {
  withDocumentStub(t);
  const { root } = await mount(PdfEditor, { defaultMode: "annotate" });
  const labels = walk(root)
    .filter((node) => classes(node).includes("pdf-editor-mode__button"))
    .map((node) => textContent(node).trim());
  assert.deepEqual(labels, ["View", "Annotate", "Sign", "Forms", "Redact"]);
});
