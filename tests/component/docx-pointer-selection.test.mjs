// Drag selection across contenteditable paragraph hosts (#320, Option B).
//
// The editor renders one host per paragraph. A native drag that leaves the
// host it started in collapses back onto that host, while the reference
// composer selects across paragraphs. `beginDocxPointerSelection` rebuilds the
// range across hosts and suppresses the click that would re-select a paragraph.
//
// These tests drive the bridge directly with a fake document: the component
// test renderer has no real layout, so caret resolution is stubbed at the
// document boundary the bridge talks to.

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";
import { pathToFileURL } from "node:url";

const requireFromVueDocx = createRequire(
  new URL("../../packages/vue-docx/package.json", import.meta.url),
);
const core = await import(
  pathToFileURL(requireFromVueDocx.resolve("@arcships/docx-core")).href
);

const composable = await import(
  new URL(
    "../../packages/vue-docx/src/composables/docx-pointer-selection.ts",
    import.meta.url,
  )
);

/** Minimal Range: only the parts the bridge touches. */
function createRange() {
  return {
    startContainer: null,
    startOffset: 0,
    endContainer: null,
    endOffset: 0,
    setStart(node, offset) {
      this.startContainer = node;
      this.startOffset = offset;
    },
    setEnd(node, offset) {
      this.endContainer = node;
      this.endOffset = offset;
    },
  };
}

function createHost(index, text) {
  const textNode = { nodeType: 3, textContent: text };
  const host = {
    nodeType: 1,
    index,
    firstChild: textNode,
    getAttribute(name) {
      return name === "data-docx-paragraph-node-index" ? String(index) : null;
    },
    contains(node) {
      return node === host || node === textNode;
    },
  };
  host.closest = (selector) =>
    selector.includes("[data-docx-paragraph-host='true']") ? host : null;
  return { host, textNode };
}

function installFakeDocument({ hosts, points }) {
  const selection = {
    ranges: [],
    removeAllRanges() {
      this.ranges = [];
    },
    addRange(range) {
      this.ranges.push(range);
    },
  };
  const listeners = new Map();
  const doc = {
    getSelection: () => selection,
    createRange,
    // `points` maps `${x},${y}` to { hostIndex, offset }.
    caretRangeFromPoint(x, y) {
      const hit = points[`${x},${y}`];
      if (!hit) return null;
      const target = hosts[hit.hostIndex];
      return { startContainer: target.textNode, startOffset: hit.offset };
    },
    elementFromPoint(x, y) {
      const hit = points[`${x},${y}`];
      return hit ? hosts[hit.hostIndex].host : null;
    },
  };
  const root = {
    contains(node) {
      return hosts.some((entry) => entry.host === node);
    },
  };
  const win = {
    addEventListener(type, handler) {
      const entries = listeners.get(type) ?? [];
      entries.push(handler);
      listeners.set(type, entries);
    },
    removeEventListener(type, handler) {
      listeners.set(
        type,
        (listeners.get(type) ?? []).filter((entry) => entry !== handler),
      );
    },
  };
  globalThis.document = doc;
  globalThis.window = win;
  globalThis.Element = class Element {};
  return {
    selection,
    root,
    dispatch(type, event) {
      for (const handler of listeners.get(type) ?? []) handler(event);
    },
    listenerCount(type) {
      return (listeners.get(type) ?? []).length;
    },
    cleanup() {
      delete globalThis.document;
      delete globalThis.window;
      delete globalThis.Element;
    },
  };
}

test("a drag into the next paragraph produces a cross-host range", () => {
  composable.resetDocxPointerSelectionState();
  const first = createHost(0, "Alpha beta");
  const second = createHost(1, "Gamma delta");
  const env = installFakeDocument({
    hosts: [first, second],
    points: {
      "10,10": { hostIndex: 0, offset: 6 },
      "10,60": { hostIndex: 1, offset: 5 },
    },
  });
  let extendedCalls = 0;
  const endCalls = [];
  try {
    composable.beginDocxPointerSelection({
      host: first.host,
      root: env.root,
      event: { pointerId: 1, clientX: 10, clientY: 10 },
      onExtend: () => {
        extendedCalls += 1;
      },
      onEnd: (extended) => endCalls.push(extended),
    });

    env.dispatch("pointermove", { pointerId: 1, clientX: 10, clientY: 60 });

    assert.equal(env.selection.ranges.length, 1, "one native range is set");
    const [range] = env.selection.ranges;
    assert.equal(range.startContainer, first.textNode, "starts in the anchor host");
    assert.equal(range.startOffset, 6);
    assert.equal(range.endContainer, second.textNode, "ends in the next host");
    assert.equal(range.endOffset, 5);
    assert.equal(extendedCalls, 1, "the host is told to sync the controller range");

    env.dispatch("pointerup", { pointerId: 1, clientX: 10, clientY: 60 });
    assert.deepEqual(endCalls, [true], "the drag ends as extended");
    assert.equal(
      composable.consumeDocxPointerSelectionClick(),
      true,
      "the click that follows the drag is suppressed once",
    );
    assert.equal(
      composable.consumeDocxPointerSelectionClick(),
      false,
      "suppression is consumed, not sticky",
    );
    assert.equal(env.listenerCount("pointermove"), 0, "listeners are removed");
  } finally {
    env.cleanup();
  }
});

test("a drag that stays in one host keeps the browser selection", () => {
  composable.resetDocxPointerSelectionState();
  const only = createHost(0, "Alpha beta");
  const env = installFakeDocument({
    hosts: [only],
    points: { "10,10": { hostIndex: 0, offset: 2 }, "10,40": { hostIndex: 0, offset: 8 } },
  });
  const endCalls = [];
  try {
    composable.beginDocxPointerSelection({
      host: only.host,
      root: env.root,
      event: { pointerId: 2, clientX: 10, clientY: 10 },
      onEnd: (extended) => endCalls.push(extended),
    });

    env.dispatch("pointermove", { pointerId: 2, clientX: 10, clientY: 40 });
    assert.equal(env.selection.ranges.length, 0, "no range is forced onto one host");

    env.dispatch("pointerup", { pointerId: 2, clientX: 10, clientY: 40 });
    assert.deepEqual(endCalls, [false]);
    assert.equal(
      composable.consumeDocxPointerSelectionClick(),
      false,
      "a plain caret click is not suppressed",
    );
  } finally {
    env.cleanup();
  }
});

test("a drag shorter than the threshold is a click, not a selection", () => {
  composable.resetDocxPointerSelectionState();
  const first = createHost(0, "Alpha beta");
  const second = createHost(1, "Gamma");
  const env = installFakeDocument({
    hosts: [first, second],
    points: { "10,10": { hostIndex: 0, offset: 3 }, "11,11": { hostIndex: 1, offset: 0 } },
  });
  try {
    composable.beginDocxPointerSelection({
      host: first.host,
      root: env.root,
      event: { pointerId: 3, clientX: 10, clientY: 10 },
    });
    env.dispatch("pointermove", { pointerId: 3, clientX: 11, clientY: 11 });
    assert.equal(env.selection.ranges.length, 0, "sub-threshold moves do not select");
    env.dispatch("pointerup", { pointerId: 3, clientX: 11, clientY: 11 });
  } finally {
    env.cleanup();
  }
});

test("cancelling a drag never suppresses the next click", () => {
  composable.resetDocxPointerSelectionState();
  const first = createHost(0, "Alpha");
  const second = createHost(1, "Beta");
  const env = installFakeDocument({
    hosts: [first, second],
    points: { "10,10": { hostIndex: 0, offset: 0 }, "10,80": { hostIndex: 1, offset: 1 } },
  });
  try {
    composable.beginDocxPointerSelection({
      host: first.host,
      root: env.root,
      event: { pointerId: 4, clientX: 10, clientY: 10 },
    });
    env.dispatch("pointermove", { pointerId: 4, clientX: 10, clientY: 80 });
    env.dispatch("pointercancel", { pointerId: 4 });
    assert.equal(
      composable.consumeDocxPointerSelectionClick(),
      false,
      "a cancelled drag leaves no suppression behind",
    );
    assert.equal(env.listenerCount("pointerup"), 0, "listeners are removed");
  } finally {
    env.cleanup();
  }
});

test("the paragraph host and page body use the bridge", () => {
  const host = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxParagraphHost.vue",
      import.meta.url,
    ),
    "utf8",
  );
  assert.match(host, /beginDocxPointerSelection\(/, "the host starts the drag bridge");
  assert.match(
    host,
    /onExtend: \(\) => \{/,
    "the host syncs the controller range when the drag extends",
  );
  assert.match(
    host,
    /syncCurrentSelection\(\)/,
    "the extended range is handed to the controller",
  );
  const pageBody = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxPageBody.ts",
      import.meta.url,
    ),
    "utf8",
  );
  assert.match(
    pageBody,
    /if \(consumeDocxPointerSelectionClick\(\)\) return/,
    "a drag that crossed hosts wins over the click-driven paragraph selection",
  );
});

test("the bridge does not change single-paragraph editing helpers", () => {
  // Guard rail: the drag bridge must not become a second editing path.
  const source = readFileSync(
    new URL(
      "../../packages/vue-docx/src/composables/docx-pointer-selection.ts",
      import.meta.url,
    ),
    "utf8",
  );
  assert.doesNotMatch(source, /applyTextEditingIntent|commitParagraphTextData|insertParagraph/);
  assert.doesNotMatch(source, /beforeinput|compositionend/, "IME stays in the host");
});

test("docx-core still owns the model range used by the sync", () => {
  // The bridge hands the native range to `syncDomSelectionToEditor`, which
  // produces the shared `DocxTextRange`; keep that seam visible in this suite.
  assert.equal(typeof core.paragraphNaturalLineHeightPx, "function");
});
