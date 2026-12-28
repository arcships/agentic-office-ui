// Mirror input surface for body paragraphs (#320, Option A, slice 1).
//
// The reference composer renders body text statically and edits it through one
// overlay textarea (analysis/docx/textarea-architecture.md §1). The host now
// supports that surface behind `inputSurface: "mirror"`; the default keeps the
// contenteditable path so existing editing behaviour is unchanged.

import assert from "node:assert/strict";
import test from "node:test";

import { readFileSync } from "node:fs";
import { importFromDemo, mount, walk } from "./vue-test-renderer.mjs";

const { DocxParagraphHost } = await importFromDemo("@arcships/vue-docx");

function paragraph(text) {
  return {
    type: "paragraph",
    children: [{ type: "text", text, style: { fontSizePt: 11 } }],
  };
}

async function mountHost(props) {
  const mounted = await mount(DocxParagraphHost, {
    paragraph: paragraph("Alpha beta"),
    paragraphIndex: 0,
    ...props,
  });
  const host = walk(mounted.root).find(
    (node) => node.props?.["data-testid"] === "editor-paragraph",
  );
  assert.ok(host, "paragraph host renders");
  return { mounted, host };
}

test("mirror mode renders the body paragraph statically", async () => {
  const { mounted, host } = await mountHost({
    editable: true,
    inputSurface: "mirror",
  });
  try {
    assert.equal(
      host.props.contenteditable,
      undefined,
      "a mirror host is not contenteditable",
    );
    const staticChild = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-host__static",
    );
    assert.ok(staticChild, "the rendered text moves into the static child");
  } finally {
    mounted.app.unmount();
  }
});

test("the default surface keeps the contenteditable host", async () => {
  const { mounted, host } = await mountHost({ editable: true });
  try {
    assert.equal(host.props.contenteditable, "true");
    const staticChild = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-host__static",
    );
    assert.equal(staticChild, undefined, "no static child in the default mode");
  } finally {
    mounted.app.unmount();
  }
});

test("a read-only mirror host stays non-editable", async () => {
  const { mounted, host } = await mountHost({
    editable: false,
    inputSurface: "mirror",
  });
  try {
    assert.equal(host.props.contenteditable, undefined);
  } finally {
    mounted.app.unmount();
  }
});

test("the overlay is an in-flow absolute child excluded from measurement", async () => {
  const { mounted, host } = await mountHost({
    editable: true,
    inputSurface: "mirror",
    mirrorOpen: true,
  });
  try {
    const textarea = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-mirror",
    );
    assert.ok(textarea, "the overlay renders inside the paragraph host");
    assert.equal(
      textarea.props["data-docx-pagination-ignore"],
      "true",
      "the overlay is excluded from page-content measurement",
    );
    assert.equal(
      textarea.props.style.position,
      "absolute",
      "the overlay is positioned by the page, not the viewport",
    );
    assert.equal(
      textarea.props.style.inset,
      "0",
      "anchored to the paragraph box",
    );
    assert.equal("transform" in textarea.props.style, false);
  } finally {
    mounted.app.unmount();
  }
});

test("the overlay geometry carries no reactive viewport tracking", () => {
  const source = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxParagraphHost.vue",
      import.meta.url,
    ),
    "utf8",
  );
  assert.doesNotMatch(source, /position: "fixed"/, "no viewport-fixed overlay");
  assert.doesNotMatch(source, /getBoundingClientRect\(\)/, "no rect tracking");
  assert.doesNotMatch(
    source,
    /addEventListener\("scroll"/,
    "scrolling must not write overlay state",
  );
});

test("the overlay does not double-bind keydown (one Enter = one split)", () => {
  // The overlay is a child of the mirror root, which already binds keydown and
  // keyup. Binding them on the textarea as well ran the handler twice per key,
  // so a single Enter split the paragraph into two new ones (issue #341).
  const source = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxParagraphHost.vue",
      import.meta.url,
    ),
    "utf8",
  );
  const textarea = source.slice(
    source.indexOf("class=\"docx-paragraph-mirror\""),
    source.indexOf("/>", source.indexOf("class=\"docx-paragraph-mirror\"")),
  );
  assert.doesNotMatch(textarea, /@keydown=/, "no keydown on the overlay");
  assert.doesNotMatch(textarea, /@keyup=/, "no keyup on the overlay");
  // Both roots keep exactly one structural-key handler each.
  assert.equal(
    (source.match(/@keydown="onKeydown"/g) ?? []).length,
    2,
    "one keydown binding per root, not one per nested surface",
  );
});

test("the editor route defaults to the mirror surface (#337)", () => {
  // C1-C10 pass with the mirror (model-level matrix: 125 paragraphs, 9 pages,
  // converged; Enter +1; undo reverts; drag 3 -> 6 with 22 rects). The DOM-draft
  // suite keeps `inputSurface: "contenteditable"` because it asserts the
  // contenteditable contract that table cells still use.
  const editor = readFileSync(
    new URL("../../packages/vue-docx/src/components/DocxEditor.vue", import.meta.url),
    "utf8",
  );
  assert.match(
    editor,
    /provide\(DOCX_INPUT_SURFACE_KEY, props\.inputSurface \?\? "mirror"\)/,
    "the editor provides the mirror surface by default",
  );
});

test("mirror rapid typing reads live controller model instead of stale props.paragraph", async () => {
  const staleParagraph = paragraph("Alpha");
  const modelParagraph = paragraph("Alpha");
  const committed = [];
  const ranges = [];
  const controller = {
    documentLoadNonce: 1,
    selection: { kind: "paragraph", nodeIndex: 0 },
    model: { nodes: [modelParagraph] },
    beginSelectionSession() {},
    setTextSelection() {},
    setActiveTextRange(range) {
      ranges.push(range.start.offset);
    },
    registerTextDraftFlusher() {
      return () => {};
    },
  };
  const { mounted, host } = await mountHost({
    paragraph: staleParagraph,
    editable: true,
    inputSurface: "mirror",
    mirrorOpen: true,
    controller,
    onTextInput: (_nodeIndex, text) => {
      committed.push(text);
      modelParagraph.children = [{ type: "text", text, style: { fontSizePt: 11 } }];
    },
  });
  try {
    const textarea = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-mirror",
    );
    assert.ok(textarea, "mirror textarea renders");
    textarea.value = "Alpha";
    textarea.selectionStart = 5;
    textarea.selectionEnd = 5;
    textarea.setSelectionRange = (start, end) => {
      textarea.selectionStart = start;
      textarea.selectionEnd = end;
    };

    for (const ch of ["T", "G", "Z"]) {
      textarea.value += ch;
      textarea.selectionStart = textarea.value.length;
      textarea.selectionEnd = textarea.value.length;
      textarea.props.onInput({ target: textarea });
      host.props.onKeyup({ key: ch });
    }

    assert.equal(textarea.value, "AlphaTGZ", "onKeyup must not erase typed text against stale props.paragraph");
    assert.deepEqual(committed, ["AlphaT", "AlphaTG", "AlphaTGZ"]);
    assert.deepEqual(ranges, [6, 7, 8], "syncMirrorSelection must project post-commit caret offsets");
  } finally {
    mounted.app.unmount();
  }
});

test("restoreDomSelectionFromTextRange targets mirror textarea without touching window selection", async () => {
  const { restoreDomSelectionFromTextRange } = await import(
    "../../packages/vue-docx/src/composables/editor-selection.ts"
  );
  let removeCalled = false;
  let addCalled = false;
  let focused = false;
  const textarea = {
    value: "Old text",
    selectionStart: 0,
    selectionEnd: 0,
    focus() {
      focused = true;
    },
    setSelectionRange(start, end) {
      this.selectionStart = start;
      this.selectionEnd = end;
    },
  };
  const host = {
    dataset: { docxParagraphHost: "true", docxParagraphNodeIndex: "0" },
    contains(node) {
      return node === this || node === textarea;
    },
    querySelector(selector) {
      return selector === "textarea.docx-paragraph-mirror" ? textarea : null;
    },
    matches(selector) {
      return selector.includes("data-docx-paragraph-host='true'");
    },
  };
  const ownerDocument = {
    activeElement: null,
    getSelection() {
      return {
        removeAllRanges() {
          removeCalled = true;
        },
        addRange() {
          addCalled = true;
        },
      };
    },
  };
  const root = {
    ownerDocument,
    querySelector(selector) {
      return selector.includes("data-docx-paragraph-host='true'") && selector.includes('data-docx-paragraph-node-index="0"')
        ? host
        : null;
    },
  };
  const location = { kind: "paragraph", nodeIndex: 0 };
  const restored = restoreDomSelectionFromTextRange(
    root,
    {
      start: { location, offset: 6 },
      end: { location, offset: 6 },
    },
    {
      focus: true,
      sourceModel: { nodes: [paragraph("Alpha beta")] },
      revisionDisplay: "inline",
    },
  );
  assert.equal(restored, true);
  assert.equal(textarea.value, "Alpha beta", "model text must sync onto mirror textarea");
  assert.equal(textarea.selectionStart, 6);
  assert.equal(textarea.selectionEnd, 6);
  assert.equal(focused, true);
  assert.equal(removeCalled, false, "must not call selection.removeAllRanges() on mirror host");
  assert.equal(addCalled, false, "must not call selection.addRange() on mirror host");
});

test("right-click on mirror paragraph preserves selection and does not emit mirrorActivate", async () => {
  const expandedRange = {
    start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 1 },
    end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 5 },
  };
  let mirrorActivated = 0;
  let selectionUpdates = 0;
  const controller = {
    documentLoadNonce: 1,
    selection: { kind: "paragraph", nodeIndex: 0 },
    activeTextRange: expandedRange,
    model: { nodes: [paragraph("Alpha beta")] },
    beginSelectionSession() {},
    clearSelectionSession() {},
    setTextSelection() {},
    setActiveTextRange() {
      selectionUpdates += 1;
    },
    registerTextDraftFlusher() {
      return () => {};
    },
  };
  const { mounted, host } = await mountHost({
    editable: true,
    inputSurface: "mirror",
    mirrorOpen: true,
    controller,
    onMirrorActivate: () => {
      mirrorActivated += 1;
    },
  });
  try {
    const textarea = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-mirror",
    );
    assert.ok(textarea, "mirror textarea renders");
    textarea.value = "Alpha beta";
    textarea.selectionStart = 1;
    textarea.selectionEnd = 5;
    assert.equal(
      textarea.props.onPointerdown,
      undefined,
      "mirror textarea must not duplicate onPointerdown",
    );

    let defaultPrevented = false;
    host.props.onMousedown({
      button: 2,
      preventDefault() {
        defaultPrevented = true;
      },
    });
    host.props.onPointerdown({
      button: 2,
      pointerId: 1,
      clientX: 10,
      clientY: 10,
      target: textarea,
      preventDefault() {},
    });
    host.props.onMouseup({ button: 2 });

    assert.equal(defaultPrevented, true, "right-click mousedown must preventDefault on expanded range");
    assert.equal(mirrorActivated, 0, "right-click must not emit mirrorActivate");
    assert.equal(textarea.selectionStart, 1, "textarea selectionStart must stay intact");
    assert.equal(textarea.selectionEnd, 5, "textarea selectionEnd must stay intact");
    assert.equal(selectionUpdates, 0, "right-click must not overwrite activeTextRange");
  } finally {
    mounted.app.unmount();
  }
});

test("syncDomSelectionToEditor reads mirror textarea range and preserves expanded range for context menu", async () => {
  const { syncDomSelectionToEditor } = await import(
    "../../packages/vue-docx/src/composables/editor-selection.ts"
  );
  const location = { kind: "paragraph", nodeIndex: 0 };
  const model = { nodes: [paragraph("Alpha beta")] };

  const textarea = {
    value: "Alpha beta",
    selectionStart: 2,
    selectionEnd: 7,
    matches(selector) {
      return selector === "textarea.docx-paragraph-mirror";
    },
    closest(selector) {
      return selector.includes("data-docx-paragraph-host='true'") ? host : null;
    },
  };
  const host = {
    dataset: { docxParagraphHost: "true", docxParagraphNodeIndex: "0" },
    contains(node) {
      return node === this || node === textarea;
    },
    getAttribute(name) {
      return name === "data-docx-paragraph-node-index" ? "0" : null;
    },
    querySelector(selector) {
      return selector === "textarea.docx-paragraph-mirror" ? textarea : null;
    },
    matches(selector) {
      return selector.includes("data-docx-paragraph-host='true'");
    },
    closest(selector) {
      return selector.includes("data-docx-paragraph-host='true'") ? this : null;
    },
  };
  const ownerDocument = {
    activeElement: textarea,
    getSelection() {
      return {
        isCollapsed: true,
        rangeCount: 1,
        getRangeAt() {
          return {
            startContainer: host,
            startOffset: 0,
            endContainer: host,
            endOffset: 0,
          };
        },
      };
    },
  };
  const root = {
    ownerDocument,
    contains(node) {
      return node === host || node === textarea;
    },
  };

  let activeTextRange = undefined;
  const editor = {
    model,
    showTrackedChanges: false,
    revisionDisplay: "inline",
    get activeTextRange() {
      return activeTextRange;
    },
    setActiveTextRange(range) {
      activeTextRange = range;
    },
  };

  const synced = syncDomSelectionToEditor(editor, root);
  assert.deepEqual(synced, {
    start: { location, offset: 2 },
    end: { location, offset: 7 },
  });
  assert.deepEqual(activeTextRange, synced);

  // When focus moves into context menu chrome, a collapsed selection must not collapse activeTextRange.
  const menuItem = {
    matches() {
      return false;
    },
    closest(selector) {
      return selector.includes(".docx-context-menu") ? {} : null;
    },
  };
  ownerDocument.activeElement = menuItem;
  const preservedByFocus = syncDomSelectionToEditor(editor, root);
  assert.deepEqual(preservedByFocus, synced);
  assert.deepEqual(activeTextRange, synced);

  // When preserveExpandedSelection is explicitly true, even outside chrome focus, preserve activeTextRange.
  ownerDocument.activeElement = host;
  const collapsedSelection = {
    isCollapsed: true,
    rangeCount: 1,
    getRangeAt() {
      return {
        startContainer: { nodeType: 3, textContent: "Alpha beta", parentElement: host },
        startOffset: 0,
        endContainer: { nodeType: 3, textContent: "Alpha beta", parentElement: host },
        endOffset: 0,
      };
    },
  };
  const preservedByOption = syncDomSelectionToEditor(editor, root, collapsedSelection, {
    preserveExpandedSelection: true,
  });
  assert.deepEqual(preservedByOption, synced);
  assert.deepEqual(activeTextRange, synced);
});
