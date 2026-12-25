import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";

import {
  findByTestId,
  importFromDemo,
  mount,
  textContent,
  vue,
  walk,
  waitFor,
} from "./vue-test-renderer.mjs";

const requireFromXlsxCore = createRequire(
  new URL("../../packages/xlsx-core/package.json", import.meta.url),
);
const {
  DOMParser: XmlDomParser,
  Node: XmlNode,
  XMLSerializer: XmlSerializer,
} = requireFromXlsxCore("@xmldom/xmldom");
globalThis.DOMParser ??= XmlDomParser;
globalThis.Node ??= XmlNode;
globalThis.XMLSerializer ??= XmlSerializer;
globalThis.Document ??= class Document {};
globalThis.ShadowRoot ??= class ShadowRoot {};
globalThis.ResizeObserver ??= class ResizeObserver {
  observe() {}
  unobserve() {}
  disconnect() {}
};
globalThis.requestAnimationFrame ??= (callback) => setTimeout(() => callback(Date.now()), 0);
globalThis.cancelAnimationFrame ??= (handle) => clearTimeout(handle);
if (typeof Object.prototype.getContext !== "function") {
  Object.defineProperty(Object.prototype, "getContext", {
    configurable: true,
    value: () => null,
  });
}
globalThis.window ??= {
  addEventListener() {},
  cancelAnimationFrame: globalThis.cancelAnimationFrame,
  clearInterval: globalThis.clearInterval,
  clearTimeout: globalThis.clearTimeout,
  devicePixelRatio: 1,
  getComputedStyle: () => ({ getPropertyValue: () => "" }),
  removeEventListener() {},
  requestAnimationFrame: globalThis.requestAnimationFrame,
  setInterval: globalThis.setInterval,
  setTimeout: globalThis.setTimeout,
};

const { setWasmSource } = await importFromDemo("@arcships/xlsx-core");
const {
  XlsxProposalOverlay,
  XlsxSheetSurface,
  useXlsxAgentSession,
  useXlsxViewerController,
} = await importFromDemo("@arcships/vue-xlsx");

let wasmConfigured = false;
function configureWasm() {
  if (wasmConfigured) return;
  wasmConfigured = true;
  const bytes = readFileSync(
    new URL(
      "../../packages/xlsx-core/dist/assets/duke_sheets_wasm_bg.wasm",
      import.meta.url,
    ),
  );
  setWasmSource(
    bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
  );
}

function workbookBuffer(name = "financial-model.xlsx") {
  const bytes = readFileSync(
    new URL(`../../apps/demo/public/samples/${name}`, import.meta.url),
  );
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
}

function makeMockController(sheetOverrides = {}) {
  const activeSheet = {
    colCount: 6,
    colWidths: [80, 80, 80, 80, 80, 80],
    colWidthOverridesPx: {},
    defaultColWidthPx: 80,
    defaultRowHeightPx: 24,
    freezePanes: null,
    name: "Sheet1",
    rowCount: 8,
    rowHeights: [24, 24, 24, 24, 24, 24, 24, 24],
    rowHeightOverridesPx: {},
    showGridLines: true,
    visibleCols: [0, 1, 2, 3, 4, 5],
    visibleRows: [0, 1, 2, 3, 4, 5, 6, 7],
    workbookSheetIndex: 0,
    ...sheetOverrides,
  };
  return {
    activeSheet,
    activeSheetIndex: 0,
    sheets: [activeSheet],
    zoomScale: 100,
  };
}

function makeProposal(overrides = {}) {
  return {
    id: "prop-1",
    batchId: "batch-1",
    format: "xlsx",
    status: "pending",
    summary: "Update B2:C3 values",
    author: "agent",
    createdAt: new Date().toISOString(),
    beforePreview: "B2: 10",
    afterPreview: "B2: =A1*2 (20)",
    metadata: {
      tool: "write_cells",
      sheetIndex: 0,
      sheetName: "Sheet1",
      range: { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
      a1: "B2:C3",
    },
    ...overrides,
  };
}

test("XlsxProposalOverlay renders nothing when there are no pending proposals", async () => {
  const controller = makeMockController();
  const mounted = await mount(
    vue.defineComponent({
      setup() {
        return () => vue.h(XlsxProposalOverlay, {
          controller,
          proposals: [],
        });
      },
    }),
  );
  try {
    assert.equal(findByTestId(mounted.root, "xlsx-proposal-overlay"), undefined);
  } finally {
    mounted.app.unmount();
  }
});

test("XlsxProposalOverlay renders dashed range box, before/after preview tooltip, and emits accept/reject", async () => {
  const controller = makeMockController();
  const accepted = [];
  const rejected = [];
  const proposal = makeProposal();

  const mounted = await mount(
    vue.defineComponent({
      setup() {
        return () => vue.h(XlsxProposalOverlay, {
          controller,
          proposals: [
            proposal,
            makeProposal({
              id: "prop-other-sheet",
              metadata: {
                tool: "write_cells",
                sheetIndex: 1,
                sheetName: "Sheet2",
                range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
              },
            }),
            makeProposal({ id: "prop-accepted", status: "accepted" }),
          ],
          onAccept: (id) => accepted.push(id),
          onReject: (id) => rejected.push(id),
        });
      },
    }),
  );

  try {
    const overlay = findByTestId(mounted.root, "xlsx-proposal-overlay");
    assert.ok(overlay, "overlay should render for pending proposal on active sheet");
    assert.equal(overlay.props["data-proposal-count"], 1);

    const highlights = walk(mounted.root).filter(
      (node) => node.props?.["data-testid"] === "xlsx-proposal-highlight",
    );
    assert.equal(highlights.length, 1);
    assert.equal(highlights[0].props["data-proposal-id"], "prop-1");
    assert.equal(highlights[0].props["data-range"], "B2:C3");

    const before = findByTestId(mounted.root, "xlsx-proposal-before");
    const after = findByTestId(mounted.root, "xlsx-proposal-after");
    assert.ok(before && after);
    assert.match(textContent(before), /B2: 10/);
    assert.match(textContent(after), /B2: =A1\*2 \(20\)/);

    const acceptBtn = findByTestId(mounted.root, "xlsx-proposal-accept");
    const rejectBtn = findByTestId(mounted.root, "xlsx-proposal-reject");
    assert.ok(acceptBtn && rejectBtn);
    acceptBtn.props.onClick({ stopPropagation() {} });
    rejectBtn.props.onClick({ stopPropagation() {} });
    assert.deepEqual(accepted, ["prop-1"]);
    assert.deepEqual(rejected, ["prop-1"]);
  } finally {
    mounted.app.unmount();
  }
});

test("XlsxSheetSurface omits overlay by default and wires agentSession accept/reject interactively", async () => {
  configureWasm();
  let controller;
  let session;
  const mounted = await mount(
    vue.defineComponent({
      setup() {
        controller = useXlsxViewerController({
          file: workbookBuffer(),
          fileName: "proposal-surface.xlsx",
          useWorker: false,
        });
        session = useXlsxAgentSession(controller);
        return () => vue.h(XlsxSheetSurface, {
          controller,
          agentSession: session,
        });
      },
    }),
  );

  try {
    await waitFor(
      () => controller.sourceState === "ready" || controller.error,
      "controller ready",
      10000,
    );
    assert.equal(controller.sourceState, "ready", controller.error?.message);
    await vue.nextTick();

    // Default state: no proposal overlay in DOM -> 0px visual parity impact
    assert.equal(findByTestId(mounted.root, "xlsx-proposal-overlay"), undefined);

    // Apply a review-mode proposal on the active sheet
    const tx = await session.applyAgentTransaction({
      calls: [
        {
          tool: "write_cells",
          args: {
            cells: [
              { cell: "D2", value: 40 },
              { cell: "E2", formula: "=D2*3" },
            ],
          },
        },
      ],
    });
    assert.equal(tx.applied, true);
    await vue.nextTick();

    const overlay = findByTestId(mounted.root, "xlsx-proposal-overlay");
    assert.ok(overlay, "proposal overlay should appear when session has pending proposals");
    assert.equal(overlay.props["data-proposal-count"], 1);

    // Click Reject through the overlay -> rolls back and hides overlay
    const rejectBtn = findByTestId(mounted.root, "xlsx-proposal-reject");
    assert.ok(rejectBtn);
    rejectBtn.props.onClick({ stopPropagation() {} });
    await vue.nextTick();

    assert.equal(session.getState().pendingProposals.length, 0);
    assert.equal(findByTestId(mounted.root, "xlsx-proposal-overlay"), undefined);
  } finally {
    mounted.app.unmount();
  }
});
