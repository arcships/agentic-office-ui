import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";

import {
  importFromDemo,
  mount,
  vue,
  waitFor,
} from "../component/vue-test-renderer.mjs";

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

const xlsxAgent = await import(
  new URL("../../packages/xlsx-core/dist/agent.js", import.meta.url).href
);
const {
  XLSX_AGENT_TOOLS,
  buildXlsxCellStyleInputFromArgs,
  computeXlsxCellDiffs,
  formatXlsxDiffPreview,
  getXlsxAgentToolDefinition,
  normalizeXlsxAgentCell,
  normalizeXlsxAgentRange,
  normalizeXlsxColorInput,
  validateXlsxAgentToolCall,
} = xlsxAgent;

const { setWasmSource } = await importFromDemo("@arcships/xlsx-core");
const {
  saveXlsxBytesToLocal,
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

function loadSampleBuffer(name = "charts-images.xlsx") {
  const bytes = readFileSync(
    new URL(`../../apps/demo/public/samples/${name}`, import.meta.url),
  );
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
}

async function mountController(sample = "charts-images.xlsx") {
  configureWasm();
  let controller;
  const Harness = vue.defineComponent({
    setup() {
      controller = useXlsxViewerController({
        file: loadSampleBuffer(sample),
        fileName: sample,
        useWorker: false,
      });
      return () => vue.h("div", controller.sourceState);
    },
  });
  const mounted = await mount(Harness);
  await waitFor(
    () => controller.sourceState === "ready" || controller.error,
    "controller ready",
    10000,
  );
  assert.equal(controller.sourceState, "ready", controller.error?.message);
  return {
    controller,
    async unmount() {
      mounted.app.unmount();
    },
  };
}

function readCell(controller, row, col, sheetIndex = controller.activeSheet?.workbookSheetIndex ?? 0) {
  const ws = controller.workbook.getSheet(sheetIndex);
  try {
    const cell = ws.getCellAt(row, col);
    let value;
    try {
      value = cell.toJs();
    } finally {
      cell.free();
    }
    const calc = ws.getCalculatedValueAt(row, col);
    let calculated = "";
    try {
      calculated = calc.is_empty ? "" : calc.is_error ? (calc.asError() ?? "") : calc.toString();
    } finally {
      calc.free();
    }
    const formula = ws.getFormulaAt(row, col) ?? null;
    const style = ws.getCellStyleAt(row, col);
    return { value, calculated, formula, style };
  } finally {
    ws.free();
  }
}

test("XLSX_AGENT_TOOLS exposes all 21 required tools (11 core + 10 deep) with valid JSON schemas", () => {
  const expected = [
    "read_workbook_summary",
    "read_range",
    "write_cells",
    "format_range",
    "apply_conditional_heatmap",
    "insert_or_update_chart",
    "create_table",
    "set_data_validation",
    "set_freeze_panes",
    "add_comment",
    "set_cell_image",
  ];
  const names = XLSX_AGENT_TOOLS.map((t) => t.name);
  assert.equal(names.length, 21);
  assert.deepEqual(names.slice(0, 11), expected);
  for (const extra of [
    "manage_sheets",
    "insert_delete_rows_cols",
    "merge_cells",
    "set_named_range",
    "manage_pivot_table",
    "set_hyperlink",
    "set_auto_filter",
    "set_column_row_size",
    "set_sheet_protection",
    "set_page_setup",
  ]) {
    assert.ok(names.includes(extra), `missing XLSX tool: ${extra}`);
  }
  for (const tool of XLSX_AGENT_TOOLS) {
    assert.equal(tool.format, "xlsx");
    assert.equal(tool.parameters.type, "object");
    assert.equal(typeof tool.description, "string");
    assert.ok(tool.description.length > 10);
  }
  assert.equal(getXlsxAgentToolDefinition("read_workbook_summary")?.readOnly, true);
  assert.equal(getXlsxAgentToolDefinition("read_range")?.readOnly, true);
  assert.equal(getXlsxAgentToolDefinition("write_cells")?.readOnly, false);
});

test("validateXlsxAgentToolCall enforces required keys, types, enums, and additionalProperties", () => {
  assert.equal(
    validateXlsxAgentToolCall("read_range", { tool: "read_range", args: { range: "A1:C3" } }).valid,
    true,
  );
  const missingReq = validateXlsxAgentToolCall("read_range", { tool: "read_range", args: {} });
  assert.equal(missingReq.valid, false);
  assert.match(missingReq.errors[0], /Missing required parameter "range"/);

  const badType = validateXlsxAgentToolCall("set_freeze_panes", {
    tool: "set_freeze_panes",
    args: { row: 1.5 },
  });
  assert.equal(badType.valid, false);
  assert.match(badType.errors[0], /integer/);

  const badEnum = validateXlsxAgentToolCall("apply_conditional_heatmap", {
    tool: "apply_conditional_heatmap",
    args: { range: "A1:A5", kind: "sparkline" },
  });
  assert.equal(badEnum.valid, false);
  assert.match(badEnum.errors[0], /must be one of/);

  const unknownArg = validateXlsxAgentToolCall("read_workbook_summary", {
    tool: "read_workbook_summary",
    args: { bogus: true },
  });
  assert.equal(unknownArg.valid, false);
  assert.match(unknownArg.errors[0], /Unknown parameter "bogus"/);
});

test("pure-TS agent helpers normalize ranges, colors, styles, and compute diff previews", () => {
  const norm = normalizeXlsxAgentRange("'Sales Data'!$C$5:$A$2");
  assert.ok(norm);
  assert.equal(norm.sheetName, "Sales Data");
  assert.equal(norm.a1, "A2:C5");
  assert.deepEqual(norm.range, { start: { row: 1, col: 0 }, end: { row: 4, col: 2 } });

  const cell = normalizeXlsxAgentCell("Sheet2!$B$10");
  assert.ok(cell);
  assert.equal(cell.sheetName, "Sheet2");
  assert.equal(cell.a1, "B10");
  assert.deepEqual(cell.cell, { row: 9, col: 1 });

  assert.deepEqual(normalizeXlsxColorInput("#1a2b3c"), { hex: "FF1A2B3C" });
  assert.deepEqual(normalizeXlsxColorInput("#f0a"), { hex: "FFFF00AA" });
  const style = buildXlsxCellStyleInputFromArgs({
    bold: true,
    italic: true,
    fillColor: "#FFE599",
    fontColor: "#111827",
    borderStyle: "thin",
    borderColor: "#CCCCCC",
    horizontalAlign: "right",
    numberFormat: "$#,##0.00",
  });
  assert.equal(style.font?.bold, true);
  assert.equal(style.font?.italic, true);
  assert.deepEqual(style.fill?.color, { hex: "FFFFE599" });
  assert.equal(style.alignment?.horizontal, "right");
  assert.equal(style.numberFormat?.formatString, "$#,##0.00");

  const diffs = computeXlsxCellDiffs(
    [
      { row: 0, col: 0, a1: "A1", value: 10, formula: null, displayValue: "10" },
      { row: 0, col: 1, a1: "B1", value: 20, formula: null, displayValue: "20" },
    ],
    [
      { row: 0, col: 0, a1: "A1", value: 10, formula: null, displayValue: "10" },
      { row: 0, col: 1, a1: "B1", value: 42, formula: "=A1*4.2", displayValue: "42" },
    ],
  );
  assert.equal(diffs.length, 1);
  assert.equal(diffs[0].a1, "B1");
  const preview = formatXlsxDiffPreview(diffs);
  assert.equal(preview.beforePreview, "B1: 20");
  assert.equal(preview.afterPreview, "B1: =A1*4.2 (42)");
});

test("saveXlsxBytesToLocal supports fileHandle, showSaveFilePicker, download-link, headless-noop, and abort", async () => {
  const payload = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3]);

  // 1. Explicit fileHandle
  let written = null;
  let closed = false;
  const handleResult = await saveXlsxBytesToLocal(payload, {
    fileName: "report",
    fileHandle: {
      name: "report.xlsx",
      async createWritable() {
        return {
          async write(data) { written = data; },
          async close() { closed = true; },
        };
      },
    },
  });
  assert.equal(handleResult.method, "file-system-access");
  assert.equal(handleResult.fileName, "report.xlsx");
  assert.equal(handleResult.byteLength, payload.byteLength);
  assert.equal(closed, true);
  assert.equal(written.byteLength, payload.byteLength);

  // 2. showSaveFilePicker
  const origPicker = globalThis.showSaveFilePicker;
  let pickerCalled = false;
  globalThis.showSaveFilePicker = async (opts) => {
    pickerCalled = true;
    assert.equal(opts.suggestedName, "picked.xlsx");
    return {
      name: "picked.xlsx",
      async createWritable() {
        return { async write() {}, async close() {} };
      },
    };
  };
  try {
    const pickerRes = await saveXlsxBytesToLocal(payload, { fileName: "picked.xlsx" });
    assert.equal(pickerCalled, true);
    assert.equal(pickerRes.method, "file-system-access");
  } finally {
    globalThis.showSaveFilePicker = origPicker;
  }

  // 3. download-link fallback with URL.revokeObjectURL
  const origDoc = globalThis.document;
  const origCreateObj = URL.createObjectURL;
  const origRevokeObj = URL.revokeObjectURL;
  let clicked = false;
  let revokedUrl = null;
  let downloadedName = null;
  URL.createObjectURL = () => "blob:mock-xlsx";
  URL.revokeObjectURL = (url) => { revokedUrl = url; };
  globalThis.document = {
    body: { appendChild() {}, removeChild() {} },
    createElement(tag) {
      assert.equal(tag, "a");
      return {
        style: {},
        set download(val) { downloadedName = val; },
        click() { clicked = true; },
        remove() {},
      };
    },
  };
  try {
    const dlRes = await saveXlsxBytesToLocal(payload, {
      fileName: "fallback.xlsx",
      preferFileSystemAccess: false,
    });
    assert.equal(dlRes.method, "download-link");
    assert.equal(clicked, true);
    assert.equal(downloadedName, "fallback.xlsx");
    assert.equal(revokedUrl, "blob:mock-xlsx");
  } finally {
    globalThis.document = origDoc;
    URL.createObjectURL = origCreateObj;
    URL.revokeObjectURL = origRevokeObj;
  }

  // 4. headless-noop when no DOM & no picker
  const origDoc2 = globalThis.document;
  globalThis.document = undefined;
  try {
    const noopRes = await saveXlsxBytesToLocal(payload, { fileName: "headless.xlsx" });
    assert.equal(noopRes.method, "headless-noop");
    assert.equal(noopRes.byteLength, payload.byteLength);
  } finally {
    globalThis.document = origDoc2;
  }

  // 5. AbortSignal cancellation
  const ac = new AbortController();
  ac.abort();
  await assert.rejects(
    () => saveXlsxBytesToLocal(payload, { signal: ac.signal }),
    (err) => err?.name === "AbortError",
  );
});

test("useXlsxAgentSession reads summary & range, edits cells + formulas in memory with immediate safeCalculate(), and rolls back on reject", async () => {
  const { controller, unmount } = await mountController("financial-model.xlsx");
  try {
    const session = useXlsxAgentSession(controller, { fileName: "model-edited.xlsx" });
    assert.equal(session.format, "xlsx");
    assert.equal(session.getState().isDirty, false);
    assert.equal(session.getAgentTools().length, 21);

    const events = [];
    const unsub = session.subscribe((state) => events.push(state));

    // Read-only summary does not dirty session or create proposals
    const summaryRes = await session.applyAgentTransaction({
      calls: [{ tool: "read_workbook_summary", args: {} }],
    });
    assert.equal(summaryRes.applied, false);
    assert.equal(summaryRes.results[0].ok, true);
    assert.ok(summaryRes.results[0].data.sheetCount >= 1);
    assert.equal(summaryRes.proposals.length, 0);
    assert.equal(session.getState().isDirty, false);

    // Remember original workbook instance to prove ZERO full workbook reload!
    const originalWorkbook = controller.workbook;
    const beforeRangeRes = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z1:AB2" } }],
    });
    assert.equal(beforeRangeRes.results[0].ok, true);
    assert.equal(beforeRangeRes.results[0].data.cells.length, 6);

    // Write numeric inputs + formula in review mode
    const writeRes = await session.applyAgentTransaction(
      {
        id: "batch-calc",
        calls: [
          {
            tool: "write_cells",
            args: {
              cells: [
                { cell: "Z1", value: 120 },
                { cell: "Z2", value: 30 },
                { cell: "AA1", formula: "=Z1+Z2" },
              ],
            },
          },
        ],
      },
      { mode: "review", author: "copilot" },
    );

    assert.equal(writeRes.applied, true);
    assert.equal(writeRes.results[0].ok, true);
    assert.equal(writeRes.results[0].data.recalculated, true);
    assert.equal(writeRes.proposals.length, 1);
    assert.equal(controller.workbook, originalWorkbook, "in-memory edit must not reload workbook");

    // Verify formula was calculated immediately in-place!
    const aa1 = readCell(controller, 0, 26);
    assert.equal(aa1.formula, "=Z1+Z2");
    assert.equal(aa1.calculated, "150");

    // Verify proposal preview contains diff
    const proposal = writeRes.proposals[0];
    assert.equal(proposal.status, "pending");
    assert.equal(proposal.author, "copilot");
    assert.ok(proposal.afterPreview?.includes("150"));
    assert.equal(session.getState().pendingProposals.length, 1);
    assert.equal(events.length, 1);

    // Reject rolls back Z1, Z2, AA1 cleanly in-memory
    assert.equal(session.rejectProposal(proposal.id), true);
    assert.equal(session.getState().pendingProposals.length, 0);
    assert.equal(controller.workbook, originalWorkbook);
    const rolledBack = readCell(controller, 0, 26);
    assert.equal(rolledBack.formula, null);
    assert.equal(rolledBack.calculated, "");

    // Re-apply and accept in batch
    const batchRes = await session.applyAgentTransaction({
      id: "batch-accept",
      calls: [
        { tool: "write_cells", args: { cells: [{ cell: "Z1", value: 250 }, { cell: "AA1", formula: "=Z1*2" }] } },
        { tool: "format_range", args: { range: "Z1:AA1", bold: true, fillColor: "#D9EAD3" } },
      ],
    });
    assert.equal(batchRes.proposals.length, 2);
    assert.equal(readCell(controller, 0, 26).calculated, "500");
    assert.equal(readCell(controller, 0, 25).style?.font?.bold, true);

    const accepted = session.acceptAllProposals("batch-accept");
    assert.equal(accepted, 2);
    assert.equal(session.getState().pendingProposals.length, 0);
    assert.equal(readCell(controller, 0, 26).calculated, "500");

    // Immediate mode supports undo / redo
    const immRes = await session.applyAgentTransaction(
      { calls: [{ tool: "write_cells", args: { cells: [{ cell: "Z1", value: 999 }] } }] },
      { mode: "immediate" },
    );
    assert.equal(immRes.proposals[0].status, "accepted");
    assert.equal(session.getState().pendingProposals.length, 0);
    assert.equal(readCell(controller, 0, 26).calculated, "1998");
    assert.equal(session.undo(), true);
    assert.equal(readCell(controller, 0, 26).calculated, "500");
    assert.equal(session.redo(), true);
    assert.equal(readCell(controller, 0, 26).calculated, "1998");

    // Export bytes & saveToLocal
    const exported = await session.toBytes();
    assert.ok(exported instanceof Uint8Array);
    assert.ok(exported.byteLength > 100);
    assert.equal(exported[0], 0x50);
    assert.equal(exported[1], 0x4b);

    const saved = await session.saveToLocal({ fileName: "saved-model.xlsx" });
    assert.equal(saved.byteLength, exported.byteLength);
    assert.equal(saved.fileName, "saved-model.xlsx");
    assert.equal(saved.method, "headless-noop");

    unsub();
  } finally {
    await unmount();
  }
});

test("useXlsxAgentSession authoring tools (heatmap, chart, table, validation, freeze, comment) apply, rollback, and preserve on export", async () => {
  const { controller, unmount } = await mountController("charts-images.xlsx");
  try {
    const session = useXlsxAgentSession(controller);
    const initialChartCount = controller.charts.length;
    const initialCfCount = controller.activeSheet.conditionalFormatRules.length;
    const initialCommentCount = controller.activeSheet.comments.length;

    const batch = await session.applyAgentTransaction({
      id: "batch-author",
      calls: [
        { tool: "apply_conditional_heatmap", args: { range: "B2:B6", kind: "colorScale" } },
        { tool: "set_freeze_panes", args: { row: 1, col: 1 } },
        { tool: "add_comment", args: { cell: "A1", text: "Agent note", author: "AI" } },
        { tool: "set_data_validation", args: { range: "C2:C5", validationType: "list", listSource: "High,Medium,Low" } },
        { tool: "create_table", args: { range: "A1:C5", name: "AgentTable" } },
        { tool: "insert_or_update_chart", args: { range: "A1:B5", family: "line", title: "Agent Trend" } },
      ],
    });

    assert.equal(batch.applied, true);
    for (const r of batch.results) {
      assert.equal(r.ok, true, `${r.tool} failed: ${r.error}`);
    }
    assert.equal(controller.activeSheet.conditionalFormatRules.length, initialCfCount + 1);
    assert.deepEqual(controller.activeSheet.freezePanes, { row: 1, col: 1 });
    assert.equal(controller.activeSheet.comments.length, initialCommentCount + 1);
    assert.equal(controller.charts.length, initialChartCount + 1);

    // Update the inserted chart title in place
    const insertedChartId = batch.results[5].data.chartId;
    const updateChartRes = await session.applyAgentTransaction({
      id: "batch-chart-update",
      calls: [{ tool: "insert_or_update_chart", args: { chartId: insertedChartId, title: "Updated Trend" } }],
    });
    assert.equal(updateChartRes.results[0].ok, true);
    assert.equal(controller.getChartById(insertedChartId)?.title, "Updated Trend");

    // Verify exported bytes contain valid ZIP
    const bytes = await session.toBytes();
    assert.equal(bytes[0], 0x50);
    assert.equal(bytes[1], 0x4b);
    assert.ok(bytes.byteLength > 1000);

    // Reject chart update, then reject full authoring batch (LIFO rollback)
    assert.equal(session.rejectAllProposals("batch-chart-update"), 1);
    assert.equal(controller.getChartById(insertedChartId)?.title, "Agent Trend");

    assert.equal(session.rejectAllProposals("batch-author"), 6);
    assert.equal(session.getState().pendingProposals.length, 0);
    assert.equal(controller.activeSheet.conditionalFormatRules.length, initialCfCount);
    assert.equal(controller.activeSheet.comments.length, initialCommentCount);
    assert.equal(controller.charts.length, initialChartCount);
  } finally {
    await unmount();
  }
});

test("useXlsxAgentSession review mode pushes undo entries when proposals are accepted", async () => {
  const { controller, unmount } = await mountController("charts-images.xlsx");
  try {
    const session = useXlsxAgentSession(controller);
    const beforeA2 = readCell(controller, 1, 26).raw;

    const txn = await session.applyAgentTransaction({
      id: "batch-accept-undo",
      calls: [
        { tool: "write_cells", args: { cells: [{ cell: "AA2", value: 777 }] } },
      ],
    }, { mode: "review" });
    assert.equal(txn.applied, true);
    assert.equal(txn.proposals.length, 1);
    assert.equal(readCell(controller, 1, 26).calculated, "777");

    // Accept the review proposal -> must become undoable via session.undo() / redo()
    assert.equal(session.acceptProposal(txn.proposals[0].id), true);
    assert.equal(session.getState().canUndo, true);
    assert.equal(session.undo(), true);
    assert.equal(readCell(controller, 1, 26).raw, beforeA2);
    assert.equal(session.getState().canRedo, true);
    assert.equal(session.redo(), true);
    assert.equal(readCell(controller, 1, 26).calculated, "777");
  } finally {
    await unmount();
  }
});
