import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";

import {
  findByTestId,
  importFromDemo,
  keydownEvent,
  mount,
  textContent,
  vue,
  walk,
} from "./vue-test-renderer.mjs";

// Round 3 defects (#316): typing duplicated the first character, a merged cell
// was painted as split, and Unmerge was a no-op. These tests drive the real
// controller on the demo's `charts-images.xlsx` (one merge, A7:C8, across the
// frozen column boundary) and assert the painter, the editor and the merge
// state instead of a screenshot.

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

const { setWasmSource } = await importFromDemo("@arcships/xlsx-core");
const { XlsxGrid, useXlsxViewerController } = await importFromDemo("@arcships/vue-xlsx");

const VIEWPORT = { height: 600, width: 1600 };
const GRID_COLOR = "#e4e4e7";
const DIVIDER_COLOR = "#a1a1aa";
// Body-canvas geometry for charts-images.xlsx: default columns are 70.67 px, so
// A/B is 69 and B/C is 140; rows 1-6 are 20 px and the merged rows 7-8 are 28 pt
// (37.33 px), which puts the A7:C8 region at y 120..194.
const A_B_BOUNDARY = 69;
const B_C_BOUNDARY = 140;
const MERGED_ROWS = { top: 121, bottom: 193 };

const originalGetContext = Object.getOwnPropertyDescriptor(Object.prototype, "getContext");

function chartsImages() {
  const bytes = readFileSync(
    new URL("../../apps/demo/public/samples/charts-images.xlsx", import.meta.url),
  );
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
}

let wasmConfigured = false;
/** The core package accepts one source per process, so the first mount sets it. */
function configureWasmOnce() {
  if (wasmConfigured) return;
  wasmConfigured = true;
  const bytes = readFileSync(
    new URL("../../packages/xlsx-core/dist/assets/duke_sheets_wasm_bg.wasm", import.meta.url),
  );
  setWasmSource(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
}

/** Records the draw calls that block one paint pass, tagged by canvas class. */
function createRecorder() {
  const operations = [];
  return {
    operations,
    install() {
      Object.defineProperty(Object.prototype, "getContext", {
        configurable: true,
        value() {
          const canvas = this;
          const style = {
            fillStyle: "#000000",
            strokeStyle: "#000000",
            font: "10px sans-serif",
            textAlign: "start",
            textBaseline: "alphabetic",
            lineWidth: 1,
          };
          const canvasName = () => String(canvas.props?.class ?? canvas.type)
            .split(/\s+/)
            .find((name) => name.startsWith("xlsx-grid__")) ?? String(canvas.type);
          const record = (name, args) => operations.push({
            canvas: canvasName(),
            name,
            args,
            fillStyle: style.fillStyle,
            strokeStyle: style.strokeStyle,
          });
          return new Proxy(style, {
            get(_target, property) {
              if (typeof property !== "string") return undefined;
              switch (property) {
                case "measureText":
                  return (value) => ({ width: String(value).length * 7 });
                case "createLinearGradient":
                case "createRadialGradient":
                  return () => ({ addColorStop() {} });
                case "fillRect":
                  return (x, y, width, height) => record("fillRect", [x, y, width, height]);
                case "strokeRect":
                  return (x, y, width, height) => record("strokeRect", [x, y, width, height]);
                case "fillText":
                  return (text, x, y) => record("fillText", [text, x, y]);
                case "stroke":
                  return () => record("stroke", []);
                default:
                  return () => {};
              }
            },
            set(_target, property, value) {
              style[property] = value;
              return true;
            },
          });
        },
      });
    },
    restore() {
      if (originalGetContext) Object.defineProperty(Object.prototype, "getContext", originalGetContext);
      else delete Object.prototype.getContext;
    },
  };
}

function installEnvironment() {
  const previous = {
    Document: globalThis.Document,
    ResizeObserver: globalThis.ResizeObserver,
    ShadowRoot: globalThis.ShadowRoot,
    document: globalThis.document,
    window: globalThis.window,
  };
  const frames = [];
  globalThis.window = {
    addEventListener() {},
    cancelAnimationFrame() {},
    devicePixelRatio: 1,
    removeEventListener() {},
    requestAnimationFrame: (callback) => frames.push(callback),
    setInterval: globalThis.setInterval,
    setTimeout: globalThis.setTimeout,
    clearInterval: globalThis.clearInterval,
    clearTimeout: globalThis.clearTimeout,
  };
  globalThis.ResizeObserver = class ResizeObserver {
    constructor(callback) {
      this.callback = callback;
    }
    observe() {
      this.callback([{ contentRect: { height: VIEWPORT.height, width: VIEWPORT.width } }]);
    }
    unobserve() {}
    disconnect() {}
  };
  globalThis.Document = class Document {};
  globalThis.ShadowRoot = class ShadowRoot {};
  const flush = async () => {
    while (frames.length) frames.shift()(0);
    await vue.nextTick();
  };
  const restore = () => {
    for (const [name, value] of Object.entries(previous)) {
      if (value === undefined) delete globalThis[name];
      else globalThis[name] = value;
    }
  };
  return { flush, restore };
}

async function mountGrid(t, { renderMode = "dom", record = false } = {}) {
  configureWasmOnce();
  const environment = installEnvironment();
  const recorder = record ? createRecorder() : null;
  recorder?.install();
  if (!recorder && typeof Object.prototype.getContext !== "function") {
    Object.defineProperty(Object.prototype, "getContext", {
      configurable: true,
      value: () => null,
    });
  }
  const mode = vue.ref(renderMode);
  let controller;
  const Harness = vue.defineComponent({
    setup() {
      controller = useXlsxViewerController({
        file: chartsImages(),
        fileName: "merge-edit.xlsx",
        useWorker: false,
      });
      return () => vue.h(XlsxGrid, { controller, renderMode: mode.value });
    },
  });
  const mounted = await mount(Harness);
  const deadline = Date.now() + 15_000;
  while (controller.sourceState !== "ready" && !controller.error && Date.now() < deadline) {
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
  assert.ifError(controller.error);
  const grid = findByTestId(mounted.root, "xlsx-grid");
  assert.ok(grid, "grid root renders");
  grid.getBoundingClientRect = () => ({
    bottom: VIEWPORT.height,
    height: VIEWPORT.height,
    left: 0,
    right: VIEWPORT.width,
    top: 0,
    width: VIEWPORT.width,
  });
  grid.style = {};
  grid.clientWidth = VIEWPORT.width;
  grid.clientHeight = VIEWPORT.height;
  grid.scrollLeft = 0;
  grid.scrollTop = 0;
  grid.focus = () => {};
  for (const node of walk(mounted.root)) {
    if (node.type === "canvas") node.style = {};
  }
  const paint = async () => {
    grid.props.onScroll({ type: "scroll" });
    await environment.flush();
  };
  await paint();
  t.after(() => {
    mounted.app.unmount();
    recorder?.restore();
    environment.restore();
  });
  return { ...mounted, controller, grid, paint, operations: recorder?.operations ?? [] };
}

function cells(root) {
  return walk(root).filter((node) => node.props?.role === "gridcell" && node.props?.["data-cell"]);
}

function cellsAt(root, address) {
  return cells(root).filter((node) => node.props["data-cell"] === address);
}

test("the first printable key seeds one character and is consumed", async (t) => {
  const { grid, root, controller } = await mountGrid(t);
  controller.selectCell({ row: 0, col: 0 });
  await vue.nextTick();

  const { event, preventedCount } = keydownEvent("R");
  grid.props.onKeydown(event);
  await vue.nextTick();

  const editor = findByTestId(root, "xlsx-cell-editor");
  assert.ok(editor, "the printable key opens the inline editor");
  assert.equal(editor.value ?? editor.props.value, "R", "the draft holds the character exactly once");
  // The editor takes focus on the next microtask, still inside this keydown: if
  // the browser also performs its default text insertion the cell gets "RR".
  assert.equal(event.defaultPrevented, true, "the keydown is consumed so the browser cannot insert it twice");
  assert.equal(preventedCount(), 1, "preventDefault is called exactly once");
});

test("editing a merged cell keeps one merged cell and the new value", async (t) => {
  const { root, controller, paint } = await mountGrid(t);
  assert.equal(controller.activeSheet?.mergedRegions?.length, 1, "the fixture ships one merge");
  assert.equal(cellsAt(root, "A7").length > 0, true, "the merged anchor renders");
  assert.equal(cellsAt(root, "B7").length, 0, "the covered cell does not render");
  assert.equal(cellsAt(root, "C8").length, 0, "the covered cell does not render");

  controller.selectRange({ start: { row: 6, col: 0 }, end: { row: 7, col: 2 } });
  controller.commitCellInput({ row: 6, col: 0 }, "R3");
  await vue.nextTick();
  await paint();

  assert.equal(controller.activeSheet?.mergedRegions?.length, 1, "the edit keeps the merge in the model");
  const anchor = cellsAt(root, "A7")[0];
  assert.ok(anchor, "the merged anchor still renders");
  assert.equal(textContent(anchor), "R3", "the edited value reaches the merged cell");
  assert.equal(cellsAt(root, "B7").length, 0, "the merge is not painted as split cells");
  assert.equal(cellsAt(root, "C8").length, 0, "the merge is not painted as split cells");
});

test("committing an edit keeps the merged region selected", async (t) => {
  const { grid, root, controller } = await mountGrid(t);
  controller.selectCell({ row: 6, col: 0 });
  await vue.nextTick();

  const open = keydownEvent("Enter");
  grid.props.onKeydown(open.event);
  await vue.nextTick();
  const editor = findByTestId(root, "xlsx-cell-editor");
  assert.ok(editor, "Enter opens the editor on the merged cell");
  editor.props["onUpdate:modelValue"]("R3");

  const commit = keydownEvent("Enter");
  editor.props.onKeydown(commit.event);
  await vue.nextTick();
  await vue.nextTick();

  assert.equal(controller.getCellDisplayValue({ row: 6, col: 0 }), "R3", "the draft lands in the anchor");
  assert.equal(controller.activeSheet?.mergedRegions?.length, 1, "the merge survives the edit");
  assert.deepEqual(
    controller.selection,
    { start: { row: 6, col: 0 }, end: { row: 7, col: 2 } },
    "the region stays selected so the merged cell keeps one border",
  );
});

test("canvas gridlines and the freeze divider stop at a merged region", async (t) => {
  const { operations, paint } = await mountGrid(t, { renderMode: "canvas", record: true });
  await paint();
  const bodyFills = operations.filter((operation) => operation.canvas === "xlsx-grid__body"
    && operation.name === "fillRect");
  assert.ok(bodyFills.length > 0, "the body canvas paints");

  const intersectsMerge = ([x, y, width, height]) => y < MERGED_ROWS.bottom
    && y + height > MERGED_ROWS.top
    && x <= B_C_BOUNDARY + 2
    && x + width >= A_B_BOUNDARY;
  const gridlines = bodyFills.filter((operation) => operation.fillStyle === GRID_COLOR);
  assert.equal(
    gridlines.filter((operation) => intersectsMerge(operation.args)).length,
    0,
    "no 1px gridline is painted inside the merged region",
  );
  assert.ok(
    gridlines.some((operation) => !intersectsMerge(operation.args) && operation.args[2] === 1),
    "gridlines still paint outside the merged region",
  );

  // The freeze boundary at column C is the 2px emphasis, and it must skip the
  // merged rows as well: the reference leaves the merged cell whole.
  const dividers = bodyFills.filter((operation) => operation.fillStyle === DIVIDER_COLOR
    && operation.args[2] === 2);
  assert.ok(dividers.length > 0, "the freeze divider keeps its 2px emphasis outside merges");
  assert.equal(
    dividers.filter((operation) => intersectsMerge(operation.args)).length,
    0,
    "the freeze divider does not cut through the merged region",
  );
});

test("unmerge from the anchor cell removes the merge and keeps the region selected", async (t) => {
  const { controller } = await mountGrid(t);
  assert.equal(controller.activeSheet?.mergedRegions?.length, 1, "the fixture ships one merge");

  // A click inside a merged region selects its anchor cell, not the range; the
  // engine only unmerges a range that matches the merge exactly.
  controller.selectCell({ row: 6, col: 0 });
  controller.unmergeSelection();
  await vue.nextTick();

  assert.deepEqual(controller.activeSheet?.mergedRegions ?? [], [], "Unmerge removes the merge");
  assert.deepEqual(
    controller.selection,
    { start: { row: 6, col: 0 }, end: { row: 7, col: 2 } },
    "the former region stays selected so it can merge again",
  );

  controller.mergeAndCenterSelection?.();
  await vue.nextTick();
  assert.equal(controller.activeSheet?.mergedRegions?.length, 1, "Merge & Center restores the merge");
  assert.deepEqual(controller.activeSheet?.mergedRegions?.[0], {
    start: { row: 6, col: 0 },
    end: { row: 7, col: 2 },
  });
});
