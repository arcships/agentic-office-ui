import assert from "node:assert/strict";
import test from "node:test";

import {
  findByTestId,
  importFromDemo,
  textContent,
  vue,
  walk,
} from "./vue-test-renderer.mjs";

const { PdfEditor } = await importFromDemo("@arcships/vue-pdf");
const { renderer } = await import("./vue-test-renderer.mjs").then(async (mod) => {
  // Reuse the shared DOM-free mount helper by wrapping PdfEditor with a ref.
  return { renderer: mod };
});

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

async function mountWithRef(props = {}) {
  const editorRef = vue.ref(null);
  const Wrapper = {
    setup() {
      return () => vue.h(PdfEditor, { ...props, ref: editorRef });
    },
  };
  const mounted = await renderer.mount(Wrapper);
  return { ...mounted, instance: editorRef.value };
}

function findByAriaLabel(root, label) {
  return walk(root).find((node) => node.props?.["aria-label"] === label);
}

test("PdfEditor preserves default initial chrome with no overlay or side panels", async (t) => {
  withDocumentStub(t);
  const { root, instance } = await mountWithRef({
    fileName: "contract.pdf",
    defaultMode: "annotate",
    defaultZoom: "fit-width",
  });

  assert.ok(findByTestId(root, "pdf-editor"));
  assert.equal(findByTestId(root, "pdf-editor-overlay"), undefined, "no drawing overlay when tool is inactive");
  assert.equal(
    walk(root).some((node) => node.props?.["data-slot"] === "pdf-editor-left-panel"),
    false,
  );
  assert.equal(
    walk(root).some((node) => node.props?.["data-slot"] === "pdf-editor-right-panel"),
    false,
  );

  // Exposed OfficeEditableSession<"pdf"> contract
  assert.ok(instance, "PdfEditor must expose its imperative API via ref");
  assert.equal(instance.agentSession.format, "pdf");
  assert.equal(typeof instance.applyAgentTransaction, "function");
  assert.equal(typeof instance.acceptProposal, "function");
  assert.equal(typeof instance.rejectProposal, "function");
  assert.equal(typeof instance.acceptAllProposals, "function");
  assert.equal(typeof instance.rejectAllProposals, "function");
  assert.equal(typeof instance.undo, "function");
  assert.equal(typeof instance.redo, "function");
  assert.equal(typeof instance.toBytes, "function");
  assert.equal(typeof instance.saveToLocal, "function");

  const state = instance.getState();
  assert.equal(state.format, "pdf");
  assert.equal(state.canUndo, false);
  assert.equal(state.canRedo, false);
  assert.equal(state.pendingProposals.length, 0);
});

test("PdfEditor Undo/Redo buttons toggle reactively with shared session history", async (t) => {
  withDocumentStub(t);
  const { root, instance } = await mountWithRef({
    fileName: "contract.pdf",
    defaultMode: "annotate",
  });

  const undoBtn = findByAriaLabel(root, "Undo");
  const redoBtn = findByAriaLabel(root, "Redo");
  assert.ok(undoBtn.props.disabled, "Undo starts disabled");
  assert.ok(redoBtn.props.disabled, "Redo starts disabled");

  let counter = 0;
  instance.agentSession.recordMutation({
    label: "Test edit",
    undo() { counter -= 1; },
    redo() { counter += 1; },
  });
  counter = 1;
  await vue.nextTick();

  assert.equal(instance.getState().canUndo, true);
  assert.equal(instance.undo(), true);
  assert.equal(counter, 0);
  await vue.nextTick();
  assert.equal(instance.getState().canRedo, true);
  assert.equal(instance.redo(), true);
  assert.equal(counter, 1);
});

test("PdfEditor Redact mode keeps Apply all disabled until pending redactions exist", async (t) => {
  withDocumentStub(t);
  const { root } = await mountWithRef({
    fileName: "contract.pdf",
    defaultMode: "redact",
  });

  assert.match(textContent(root), /0 pending/);
  const applyAll = walk(root).find((node) => textContent(node).trim() === "Apply all");
  assert.ok(applyAll, "Apply all button is present in Redact mode");
  assert.equal(applyAll.props.disabled, true);
});
