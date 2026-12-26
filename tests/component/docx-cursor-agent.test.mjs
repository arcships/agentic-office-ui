import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

import { importFromDemo, mount, vue, walk } from "./vue-test-renderer.mjs";

const vueDocx = await importFromDemo("@arcships/vue-docx");
const {
  DocxCaretLayer,
  DocxCursorAgent,
  DocxParagraphHost,
  DocxSelectionLayer,
  useDocxAgentSession,
  useDocxCursorAgent,
  useDocxEditor,
  resolveDocxCaretRectFromDom,
  resolveDocxCaretRectFromPretext,
  resolveDocxDomPointForOffset,
  resolveDocxSelectionRectsFromDom,
  resolveDocxSelectionRectsFromPretext,
} = vueDocx;
const { createBlankDocumentModel, paragraphText } = await importFromDemo("@arcships/docx-core");

function starterModel(texts) {
  return {
    ...createBlankDocumentModel(),
    nodes: texts.map((text) => ({
      type: "paragraph",
      children: [{ type: "text", text, style: { fontSizePt: 11 } }],
    })),
  };
}

function makeController(texts) {
  return useDocxEditor({ starterModel: starterModel(texts) });
}

function makeKeyEvent(key, extra = {}) {
  let prevented = false;
  return {
    key,
    ctrlKey: false,
    metaKey: false,
    shiftKey: false,
    altKey: false,
    isComposing: false,
    preventDefault() {
      prevented = true;
    },
    get defaultPrevented() {
      return prevented;
    },
    ...extra,
  };
}

function paragraphTexts(controller) {
  return controller.model.nodes
    .filter((node) => node.type === "paragraph")
    .map((node) => paragraphText(node));
}

function createFakeRangeDom({ spans, clientRectsByRange, rootRect = { left: 100, top: 200 } }) {
  const textNodes = spans.map((span) => {
    const textNode = {
      nodeType: 3,
      textContent: span.text,
      parentElement: null,
    };
    const element = {
      nodeType: 1,
      classList: { contains: () => false },
      closest: () => null,
      getAttribute(name) {
        if (name === "data-docx-text-start") return String(span.start);
        if (name === "data-docx-text-end") return String(span.end);
        return null;
      },
      firstChild: textNode,
      ownerDocument: null,
      getBoundingClientRect: () => ({ left: rootRect.left, top: rootRect.top, width: 300, height: 40 }),
    };
    textNode.parentElement = element;
    return { span, element, textNode };
  });

  const host = {
    nodeType: 1,
    querySelectorAll(selector) {
      if (selector === "[data-docx-text-start][data-docx-text-end]" || selector === "[data-docx-text-end]") {
        return textNodes.map((entry) => entry.element);
      }
      return [];
    },
    getBoundingClientRect: () => ({ left: rootRect.left, top: rootRect.top, width: 300, height: 40 }),
  };

  const doc = {
    createRange() {
      let startNode;
      let startOffset = 0;
      let endNode;
      let endOffset = 0;
      return {
        setStart(node, offset) {
          startNode = node;
          startOffset = offset;
        },
        setEnd(node, offset) {
          endNode = node;
          endOffset = offset;
        },
        getClientRects() {
          return clientRectsByRange({ startNode, startOffset, endNode, endOffset });
        },
        getBoundingClientRect() {
          const rects = clientRectsByRange({ startNode, startOffset, endNode, endOffset });
          return rects[0] ?? { left: 0, top: 0, width: 0, height: 0 };
        },
      };
    },
    createTreeWalker(root) {
      const match = textNodes.find((entry) => entry.element === root);
      let index = -1;
      const list = match ? [match.textNode] : [];
      return {
        currentNode: root,
        nextNode() {
          index += 1;
          return list[index] ?? null;
        },
      };
    },
  };

  for (const entry of textNodes) {
    entry.element.ownerDocument = doc;
  }

  const root = {
    ownerDocument: doc,
    scrollLeft: 0,
    scrollTop: 0,
    getBoundingClientRect: () => ({ left: rootRect.left, top: rootRect.top, width: 600, height: 800 }),
    querySelector(selector) {
      if (selector.includes("data-docx-paragraph-node-index='0'")) return host;
      return null;
    },
  };

  return { root, host, textNodes };
}

test("public API exports DocxCursorAgent, DocxCaretLayer, DocxSelectionLayer, and useDocxCursorAgent", () => {
  assert.ok(DocxCursorAgent, "DocxCursorAgent is exported");
  assert.ok(DocxCaretLayer, "DocxCaretLayer is exported");
  assert.ok(DocxSelectionLayer, "DocxSelectionLayer is exported");
  assert.equal(typeof useDocxCursorAgent, "function", "useDocxCursorAgent is exported");
});

test("DocxCursorAgent mounts a 1x1px hidden textarea positioned at caret (x, y)", async () => {
  const controller = makeController(["Hello world"]);
  const caretRect = vue.ref({ x: 142, y: 88, height: 20 });
  const agentRef = vue.ref();
  const Wrapper = vue.defineComponent({
    setup() {
      return () =>
        vue.h(DocxCursorAgent, {
          ref: agentRef,
          controller,
          editable: true,
          caretRect: caretRect.value,
        });
    },
  });

  const mounted = await mount(Wrapper);
  try {
    const textarea = walk(mounted.root).find(
      (node) => node.props?.["data-testid"] === "docx-cursor-agent-input",
    );
    assert.ok(textarea, "hidden IME textarea renders");
    assert.equal(textarea.type, "textarea");
    assert.equal(textarea.props.style.width, "1px");
    assert.equal(textarea.props.style.height, "1px");
    assert.equal(textarea.props.style.opacity, "0");
    assert.equal(textarea.props.style.pointerEvents, "none");
    assert.equal(textarea.props.style.position, "absolute");
    assert.equal(textarea.props.style.left, "142px");
    assert.equal(textarea.props.style.top, "88px");
    assert.equal(textarea.props.readonly, false);
    assert.equal(textarea.props["data-docx-pagination-ignore"], "true");

    // Moving caret via exposed API or prop updates the hidden textarea anchor.
    agentRef.value.setCaretRect({ x: 264, y: 128, height: 22 });
    await vue.nextTick();
    assert.equal(textarea.props.style.left, "264px");
    assert.equal(textarea.props.style.top, "128px");

    caretRect.value = { x: 310, y: 160, height: 20 };
    await vue.nextTick();
    assert.equal(textarea.props.style.left, "310px");
    assert.equal(textarea.props.style.top, "160px");
  } finally {
    mounted.app.unmount();
  }
});

test("DocxCursorAgent CJK IME composition flow defers commit until compositionend", () => {
  const controller = makeController(["Hi !"]);
  controller.setActiveTextRange({
    start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 3 },
    end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 3 },
  });

  const events = [];
  const agent = useDocxCursorAgent({
    controller: () => controller,
    editable: () => true,
    onCompositionChange: (state) => events.push(state),
  });
  const fakeTextarea = { value: "", focus() {}, blur() {} };
  agent.textareaRef.value = fakeTextarea;

  // Start IME session
  agent.handleCompositionStart({ data: "" });
  assert.equal(agent.isComposing.value, true);
  assert.equal(controller.selectionSessionKind, "composition");

  // Intermediate pinyin must NOT commit to the document model
  fakeTextarea.value = "ni hao";
  agent.handleCompositionUpdate({ data: "ni hao" });
  agent.handleInput({ data: "ni hao", isComposing: true, target: fakeTextarea });
  assert.equal(agent.compositionText.value, "ni hao");
  assert.deepEqual(paragraphTexts(controller), ["Hi !"]);

  // Enter during composition must NOT split paragraph
  const enterEvent = makeKeyEvent("Enter");
  agent.handleKeydown(enterEvent);
  assert.equal(enterEvent.defaultPrevented, false);
  assert.equal(paragraphTexts(controller).length, 1);

  // Final commit inserts composed CJK text and clears textarea
  agent.handleCompositionEnd({ data: "你好世界" });
  assert.equal(agent.isComposing.value, false);
  assert.equal(agent.compositionText.value, "");
  assert.equal(fakeTextarea.value, "");
  assert.equal(controller.selectionSessionKind, "idle");
  assert.deepEqual(paragraphTexts(controller), ["Hi 你好世界!"]);
  assert.equal(controller.activeTextRange.start.offset, 7);
  assert.equal(events[0].active, true);
  assert.equal(events[events.length - 1].active, false);
});

test("keyboard typing, Backspace, Delete, Enter split, and Arrow/Home/End navigation", () => {
  const controller = makeController(["Alpha", "Beta"]);
  controller.setActiveTextRange({
    start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 5 },
    end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 5 },
  });

  const agent = useDocxCursorAgent({
    controller: () => controller,
    editable: () => true,
  });
  agent.textareaRef.value = { value: "" };

  // Plain typing
  agent.handleInput({ data: "!", isComposing: false, target: agent.textareaRef.value });
  assert.deepEqual(paragraphTexts(controller), ["Alpha!", "Beta"]);
  assert.equal(controller.activeTextRange.start.offset, 6);

  // Backspace deletes last char
  agent.handleKeydown(makeKeyEvent("Backspace"));
  assert.deepEqual(paragraphTexts(controller), ["Alpha", "Beta"]);
  assert.equal(controller.activeTextRange.start.offset, 5);

  // ArrowLeft moves caret left; Delete removes char forward
  agent.handleKeydown(makeKeyEvent("ArrowLeft"));
  assert.equal(controller.activeTextRange.start.offset, 4);
  agent.handleKeydown(makeKeyEvent("Delete"));
  assert.deepEqual(paragraphTexts(controller), ["Alph", "Beta"]);

  // Home moves to 0; End moves to length
  agent.handleKeydown(makeKeyEvent("Home"));
  assert.equal(controller.activeTextRange.start.offset, 0);
  agent.handleKeydown(makeKeyEvent("End"));
  assert.equal(controller.activeTextRange.start.offset, 4);

  // ArrowDown moves to second paragraph; ArrowUp returns to first
  agent.handleKeydown(makeKeyEvent("ArrowDown"));
  assert.equal(controller.activeTextRange.start.location.nodeIndex, 1);
  assert.equal(controller.activeTextRange.start.offset, 4);
  agent.handleKeydown(makeKeyEvent("ArrowUp"));
  assert.equal(controller.activeTextRange.start.location.nodeIndex, 0);

  // Enter splits paragraph at offset 2
  controller.setActiveTextRange({
    start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 2 },
    end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 2 },
  });
  agent.handleKeydown(makeKeyEvent("Enter"));
  assert.deepEqual(paragraphTexts(controller), ["Al", "ph", "Beta"]);

  // Backspace at start of paragraph merges back
  controller.setActiveTextRange({
    start: { location: { kind: "paragraph", nodeIndex: 1 }, offset: 0 },
    end: { location: { kind: "paragraph", nodeIndex: 1 }, offset: 0 },
  });
  agent.handleKeydown(makeKeyEvent("Backspace"));
  assert.deepEqual(paragraphTexts(controller), ["Alph", "Beta"]);
});

test("clipboard and undo/redo shortcuts (Ctrl+A/C/X/V/Z/Y)", async () => {
  const controller = makeController(["One", "Two"]);
  const agent = useDocxCursorAgent({
    controller: () => controller,
    editable: () => true,
  });
  agent.textareaRef.value = { value: "" };

  // Ctrl+A selects across all body paragraphs
  agent.handleKeydown(makeKeyEvent("a", { ctrlKey: true }));
  assert.equal(controller.activeTextRange.start.location.nodeIndex, 0);
  assert.equal(controller.activeTextRange.start.offset, 0);
  assert.equal(controller.activeTextRange.end.location.nodeIndex, 1);
  assert.equal(controller.activeTextRange.end.offset, 3);

  // Copy event populates clipboardData
  const copied = new Map();
  agent.handleCopy({
    preventDefault() {},
    clipboardData: {
      setData(mime, value) {
        copied.set(mime, value);
      },
    },
  });
  assert.equal(copied.get("text/plain"), "One\nTwo");

  // Ctrl+X deletes expanded selection
  agent.handleKeydown(makeKeyEvent("x", { ctrlKey: true }));
  assert.deepEqual(paragraphTexts(controller), [""]);

  // Ctrl+Z undoes cut
  agent.handleKeydown(makeKeyEvent("z", { ctrlKey: true }));
  assert.deepEqual(paragraphTexts(controller), ["One", "Two"]);

  // Ctrl+Y redoes cut; Ctrl+Shift+Z also redoes after undo
  agent.handleKeydown(makeKeyEvent("y", { ctrlKey: true }));
  assert.deepEqual(paragraphTexts(controller), [""]);
  agent.handleKeydown(makeKeyEvent("z", { ctrlKey: true }));
  assert.deepEqual(paragraphTexts(controller), ["One", "Two"]);
  agent.handleKeydown(makeKeyEvent("Z", { ctrlKey: true, shiftKey: true }));
  assert.deepEqual(paragraphTexts(controller), [""]);

  // Paste event commits plain text via controller
  let pastePrevented = false;
  agent.handlePaste({
    preventDefault() {
      pastePrevented = true;
    },
    clipboardData: {
      getData(mime) {
        return mime === "text/plain" ? "Pasted" : "";
      },
    },
  });
  assert.equal(pastePrevented, true);
  await Promise.resolve();
  assert.deepEqual(paragraphTexts(controller), ["Pasted"]);
});

test("DocxCaretLayer renders blinking token-styled caret and hides when unfocused or readOnly", async () => {
  const mounted = await mount(DocxCaretLayer, {
    rect: { x: 48, y: 120, height: 18 },
    visible: true,
    focused: true,
    blink: true,
  });
  try {
    const caret = walk(mounted.root).find(
      (node) => node.props?.["data-testid"] === "docx-caret",
    );
    assert.ok(caret, "caret renders when visible & focused");
    assert.equal(caret.props.style.left, "48px");
    assert.equal(caret.props.style.top, "120px");
    assert.equal(caret.props.style.height, "18px");
    assert.match(String(caret.props.class), /docx-caret-layer__caret--blink/);
  } finally {
    mounted.app.unmount();
  }

  const hidden = await mount(DocxCaretLayer, {
    rect: { x: 48, y: 120, height: 18 },
    visible: false,
    focused: true,
  });
  try {
    const caret = walk(hidden.root).find(
      (node) => node.props?.["data-testid"] === "docx-caret",
    );
    assert.equal(caret, undefined, "caret hidden when visible=false");
  } finally {
    hidden.app.unmount();
  }

  const source = readFileSync(
    new URL("../../packages/vue-docx/src/components/DocxCaretLayer.vue", import.meta.url),
    "utf8",
  );
  assert.match(source, /var\(--office-primary\)/, "uses --office-primary token");
  assert.doesNotMatch(source, /#[0-9a-fA-F]{3,8}/, "no bare hex colours");
});

test("DocxSelectionLayer renders multi-line selection rects from props, DOM offset spans, and Pretext", async () => {
  // 1) Explicit multi-line rects prop
  const mounted = await mount(DocxSelectionLayer, {
    rects: [
      { x: 10, y: 20, width: 200, height: 18, key: "line-0" },
      { x: 10, y: 38, width: 120, height: 18, key: "line-1" },
    ],
    active: true,
  });
  try {
    const rects = walk(mounted.root).filter(
      (node) => node.props?.["data-testid"] === "docx-selection-rect",
    );
    assert.equal(rects.length, 2, "renders both line rects");
    assert.equal(rects[0].props.style.left, "10px");
    assert.equal(rects[0].props.style.top, "20px");
    assert.equal(rects[0].props.style.width, "200px");
    assert.equal(rects[1].props.style.top, "38px");
    assert.equal(rects[1].props.style.width, "120px");
  } finally {
    mounted.app.unmount();
  }

  // 2) DOM mapping via [data-docx-text-start]/[data-docx-text-end]
  const { root } = createFakeRangeDom({
    spans: [
      { start: 0, end: 5, text: "Hello" },
      { start: 5, end: 11, text: " world" },
    ],
    rootRect: { left: 100, top: 200 },
    clientRectsByRange: () => [
      { left: 110, top: 220, width: 90, height: 18 },
      { left: 110, top: 238, width: 65, height: 18 },
    ],
  });
  const range = {
    start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 1 },
    end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 10 },
  };
  const domRects = resolveDocxSelectionRectsFromDom(root, range);
  assert.equal(domRects.length, 2);
  assert.deepEqual(
    domRects.map(({ x, y, width, height }) => ({ x, y, width, height })),
    [
      { x: 10, y: 20, width: 90, height: 18 },
      { x: 10, y: 38, width: 65, height: 18 },
    ],
  );
  const caretRect = resolveDocxCaretRectFromDom(root, range);
  assert.deepEqual(caretRect, { x: 10, y: 20, height: 18 });

  // 3) Pretext adapter maps caret and multi-line selection rects
  const pretextLayout = {
    text: "Hello\nworld",
    font: "16px Arial",
    lineHeightPx: 20,
    lineCount: 2,
    height: 40,
    lineMetrics: [],
    lines: [
      {
        y: 0,
        baselineYPx: 15,
        metrics: { heightPx: 20, ascentPx: 15, descentPx: 5 },
        fragments: [
          { text: "Hello", startOffset: 0, endOffset: 5, x: 0, width: 40, font: "16px Arial" },
        ],
      },
      {
        y: 20,
        baselineYPx: 35,
        metrics: { heightPx: 20, ascentPx: 15, descentPx: 5 },
        fragments: [
          { text: "world", startOffset: 6, endOffset: 11, x: 0, width: 42, font: "16px Arial" },
        ],
      },
    ],
  };
  const pretextCaret = resolveDocxCaretRectFromPretext(pretextLayout, 6, { x: 12, y: 24 });
  assert.equal(pretextCaret.x, 12);
  assert.equal(pretextCaret.y, 44);
  assert.equal(pretextCaret.height, 20);
  const pretextRects = resolveDocxSelectionRectsFromPretext(pretextLayout, 0, 11, { x: 12, y: 24 });
  assert.equal(pretextRects.length, 2);
  assert.equal(pretextRects[0].y, 24);
  assert.equal(pretextRects[1].y, 44);

  const source = readFileSync(
    new URL("../../packages/vue-docx/src/components/DocxSelectionLayer.vue", import.meta.url),
    "utf8",
  );
  assert.match(source, /--office-/, "uses --office-* token");
  assert.doesNotMatch(source, /#[0-9a-fA-F]{3,8}/, "no bare hex colours");
});

test("readOnly guard blocks mutations while keeping navigation and copy", async () => {
  const controller = makeController(["Immutable"]);
  controller.setActiveTextRange({
    start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 4 },
    end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 4 },
  });

  const agent = useDocxCursorAgent({
    controller: () => controller,
    editable: () => true,
    readOnly: () => true,
  });
  agent.textareaRef.value = { value: "" };

  assert.equal(agent.isEditable.value, false);

  agent.handleInput({ data: "X", isComposing: false, target: agent.textareaRef.value });
  agent.handleCompositionStart({ data: "" });
  agent.handleCompositionEnd({ data: "改" });
  const bs = makeKeyEvent("Backspace");
  agent.handleKeydown(bs);
  assert.equal(bs.defaultPrevented, true);
  const enter = makeKeyEvent("Enter");
  agent.handleKeydown(enter);
  assert.equal(enter.defaultPrevented, true);
  const cut = makeKeyEvent("x", { ctrlKey: true });
  agent.handleKeydown(cut);
  assert.equal(cut.defaultPrevented, true);
  let pastePrevented = false;
  agent.handlePaste({
    preventDefault() {
      pastePrevented = true;
    },
    clipboardData: { getData: () => "boom" },
  });
  assert.equal(pastePrevented, true);
  assert.deepEqual(paragraphTexts(controller), ["Immutable"]);

  // Arrow navigation and Ctrl+A remain allowed in read-only mode
  agent.handleKeydown(makeKeyEvent("ArrowLeft"));
  assert.equal(controller.activeTextRange.start.offset, 3);
  agent.handleKeydown(makeKeyEvent("a", { ctrlKey: true }));
  assert.equal(controller.activeTextRange.start.offset, 0);
  assert.equal(controller.activeTextRange.end.offset, 9);

  // Component sets readonly on textarea and hides caret
  const mounted = await mount(DocxCursorAgent, {
    controller,
    editable: false,
    caretRect: { x: 10, y: 10, height: 18 },
  });
  try {
    const textarea = walk(mounted.root).find(
      (node) => node.props?.["data-testid"] === "docx-cursor-agent-input",
    );
    assert.equal(textarea.props.readonly, true);
    const caret = walk(mounted.root).find(
      (node) => node.props?.["data-testid"] === "docx-caret",
    );
    assert.equal(caret, undefined, "caret is hidden when editable=false");
  } finally {
    mounted.app.unmount();
  }
});

test("DocxParagraphHost cursor-agent mode renders statically without mirror textarea", async () => {
  const mounted = await mount(DocxParagraphHost, {
    paragraph: {
      type: "paragraph",
      children: [{ type: "text", text: "Static text", style: { fontSizePt: 11 } }],
    },
    paragraphIndex: 0,
    editable: true,
    inputSurface: "cursor-agent",
  });
  try {
    const host = walk(mounted.root).find(
      (node) => node.props?.["data-testid"] === "editor-paragraph",
    );
    assert.ok(host);
    assert.equal(host.props.contenteditable, undefined);
    const staticChild = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-host__static",
    );
    assert.ok(staticChild, "renders static wrapper");
    const mirror = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-mirror",
    );
    assert.equal(mirror, undefined, "no per-paragraph mirror textarea");
  } finally {
    mounted.app.unmount();
  }
});

test("useDocxAgentSession syncs live edits bidirectionally with real useDocxEditor without manual setModel", async () => {
  const controller = makeController(["Original invoice header", "Second paragraph"]);
  const session = useDocxAgentSession(controller, { defaultMode: "review", defaultAuthor: "Agent" });

  // 1. Agent review edit pushes live changes directly into useDocxEditor's controller.model
  const txn = await session.applyAgentTransaction({
    calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: 0, text: "Revised invoice header" } }],
  });
  assert.equal(txn.applied, true);
  assert.equal(txn.proposals.length, 1);
  assert.equal(paragraphText(controller.model.nodes[0]), "Revised invoice header");
  assert.equal(controller.isDirty, true);

  // 2. Rejecting proposal restores controller.model live
  assert.equal(session.rejectProposal(txn.proposals[0].id), true);
  assert.equal(paragraphText(controller.model.nodes[0]), "Original invoice header");

  // 3. Undo/redo push live state back to controller.model
  assert.equal(session.undo(), true);
  assert.equal(paragraphText(controller.model.nodes[0]), "Revised invoice header");
  assert.equal(session.redo(), true);
  assert.equal(paragraphText(controller.model.nodes[0]), "Original invoice header");

  // 4. Manual editor edit is observed by session on subsequent Agent transaction
  controller.commitParagraphText(1, "Human typed paragraph");
  const readRes = await session.applyAgentTransaction({
    calls: [{ tool: "read_paragraphs", args: { startIndex: 1, count: 1 } }],
  });
  assert.equal(readRes.results[0].ok, true);
  assert.equal(readRes.results[0].data.paragraphs[0].text, "Human typed paragraph");
});

test("resolveDocxDomPointForOffset resolves line 1 and line 2 offsets on sliced multi-line deterministic spans", () => {
  const { root } = createFakeRangeDom({
    spans: [
      { start: 0, end: 6, text: "Hello " },
      { start: 6, end: 12, text: "world!" },
      { start: 12, end: 18, text: " 12345" },
    ],
    clientRectsByRange: () => [{ left: 100, top: 200, width: 10, height: 16 }],
  });
  const host = root.querySelector("[data-docx-paragraph-host='true'][data-docx-paragraph-node-index='0']");

  const ptLine1 = resolveDocxDomPointForOffset(host, 9, "end");
  assert.ok(ptLine1);
  assert.equal(ptLine1.node.textContent, "world!");
  assert.equal(ptLine1.offset, 3);

  const ptLine2 = resolveDocxDomPointForOffset(host, 15, "end");
  assert.ok(ptLine2);
  assert.equal(ptLine2.node.textContent, " 12345");
  assert.equal(ptLine2.offset, 3);
});
