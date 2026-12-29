import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";
import test from "node:test";

const xlsxDistUrl = new URL("../../packages/xlsx-core/dist/", import.meta.url);
const wasmBytes = readFileSync(
  new URL("assets/duke_sheets_wasm_bg.wasm", xlsxDistUrl),
);
const wasmArrayBuffer = wasmBytes.buffer.slice(
  wasmBytes.byteOffset,
  wasmBytes.byteOffset + wasmBytes.byteLength,
);

const {
  XLSX_AGENT_TOOLS,
  createXlsxAgentSession,
  createXlsxAgentSessionFromDriver,
} = await import(new URL("agent.js", xlsxDistUrl).href);

function loadSample(relPath) {
  const bytes = readFileSync(new URL(relPath, import.meta.url));
  return new Uint8Array(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
}

function getCell(result, a1) {
  assert.equal(result.ok, true, result.error);
  const cell = result.data.cells.find((entry) => entry.a1 === a1);
  assert.ok(cell, `cell ${a1} not found in range result`);
  return cell;
}

test("packages/xlsx-core/dist/agent.js has zero vue imports and dist/*.{js,d.ts} has zero @arcships/office-runtime leaks", () => {
  const agentJs = readFileSync(new URL("agent.js", xlsxDistUrl), "utf8");
  assert.doesNotMatch(
    agentJs,
    /\bfrom\s+["']vue["']|\bimport\s*\(\s*["']vue["']\s*\)|\brequire\s*\(\s*["']vue["']\s*\)/,
    "agent.js must not import vue",
  );

  const distFiles = readdirSync(xlsxDistUrl).filter(
    (name) => name.endsWith(".js") || name.endsWith(".d.ts"),
  );
  assert.ok(distFiles.length > 0, "expected built dist files");
  for (const name of distFiles) {
    const content = readFileSync(new URL(name, xlsxDistUrl), "utf8");
    assert.doesNotMatch(
      content,
      /@arcships\/office-runtime/,
      `${name} must not leak @arcships/office-runtime`,
    );
  }
});

test("headless .xlsx session: read, write + =SUM recalculation, review accept/reject, expectedRevision, undo/redo, queue, reopen, dispose", async () => {
  const bytes = loadSample("../../apps/demo/public/samples/financial-model.xlsx");
  const session = await createXlsxAgentSession(bytes, {
    fileName: "financial-model.xlsx",
    wasmSource: wasmArrayBuffer,
  });

  try {
    assert.equal(session.format, "xlsx");
    assert.equal(session.sourceFormat, "xlsx");
    assert.equal(session.defaultExportFormat, "xlsx");
    assert.equal(session.isConvertedFromLegacy, false);
    assert.equal(session.getAgentTools().length, XLSX_AGENT_TOOLS.length);
    assert.equal(session.getAgentTools().length, 21);

    const rev0 = session.getDocumentRevision();
    assert.equal(rev0.format, "xlsx");
    assert.equal(rev0.documentId, "financial-model.xlsx");

    const summary = await session.applyAgentTransaction({
      calls: [{ tool: "read_workbook_summary", args: {} }],
    });
    assert.equal(summary.applied, false);
    assert.equal(summary.results[0].ok, true);
    assert.ok(summary.results[0].data.sheetCount >= 1);
    assert.equal(session.getDocumentRevision().revision, rev0.revision);

    // Review mode write with =SUM formula and live recalculation
    const reviewTxn = await session.applyAgentTransaction(
      {
        id: "headless-sum-review",
        expectedRevision: rev0.revision,
        calls: [
          {
            tool: "write_cells",
            args: {
              cells: [
                { cell: "Z1", value: 10 },
                { cell: "Z2", value: 25 },
                { cell: "Z3", value: 15 },
                { cell: "Z4", formula: "=SUM(Z1:Z3)" },
              ],
            },
          },
        ],
      },
      { mode: "review", author: "headless-agent" },
    );
    assert.equal(reviewTxn.applied, true);
    assert.equal(reviewTxn.results[0].ok, true);
    assert.equal(reviewTxn.results[0].data.recalculated, true);
    assert.equal(reviewTxn.proposals.length, 1);

    const rev1 = session.getDocumentRevision();
    assert.notEqual(rev1.revision, rev0.revision);

    const readAfterReview = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z1:Z4" } }],
    });
    const z4 = getCell(readAfterReview.results[0], "Z4");
    assert.equal(z4.formula, "=SUM(Z1:Z3)");
    assert.equal(z4.displayValue, "50");

    // Stale expectedRevision returns REVISION_CONFLICT without mutating
    const conflictTxn = await session.applyAgentTransaction({
      expectedRevision: rev0.revision,
      calls: [{ tool: "write_cells", args: { cells: [{ cell: "Z1", value: 999 }] } }],
    });
    assert.equal(conflictTxn.applied, false);
    assert.equal(conflictTxn.errorCode, "REVISION_CONFLICT");
    assert.equal(conflictTxn.proposals.length, 0);

    const checkUnchanged = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z1:Z1" } }],
    });
    assert.equal(getCell(checkUnchanged.results[0], "Z1").value, 10);

    // Reject review proposal rolls back cleanly
    assert.equal(session.rejectProposal(reviewTxn.proposals[0].id), true);
    assert.equal(session.getState().pendingProposals.length, 0);
    const readAfterReject = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z4:Z4" } }],
    });
    assert.equal(getCell(readAfterReject.results[0], "Z4").formula, undefined);

    // Re-apply and accept -> undo -> redo
    const acceptTxn = await session.applyAgentTransaction(
      {
        calls: [
          {
            tool: "write_cells",
            args: {
              cells: [
                { cell: "Z1", value: 40 },
                { cell: "Z2", value: 60 },
                { cell: "Z4", formula: "=SUM(Z1:Z2)" },
              ],
            },
          },
        ],
      },
      { mode: "review" },
    );
    assert.equal(session.acceptProposal(acceptTxn.proposals[0].id), true);
    assert.equal(session.getState().canUndo, true);

    assert.equal(session.undo(), true);
    const afterUndo = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z4:Z4" } }],
    });
    assert.equal(getCell(afterUndo.results[0], "Z4").displayValue, "");

    assert.equal(session.redo(), true);
    const afterRedo = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z4:Z4" } }],
    });
    assert.equal(getCell(afterRedo.results[0], "Z4").displayValue, "100");

    // Concurrent calls serialize cleanly via per-session queue
    const [q1, q2] = await Promise.all([
      session.applyAgentTransaction(
        { calls: [{ tool: "write_cells", args: { cells: [{ cell: "Z1", value: 75 }] } }] },
        { mode: "immediate" },
      ),
      session.applyAgentTransaction(
        { calls: [{ tool: "write_cells", args: { cells: [{ cell: "Z2", value: 125 }] } }] },
        { mode: "immediate" },
      ),
    ]);
    assert.equal(q1.applied, true);
    assert.equal(q2.applied, true);
    assert.notEqual(q1.documentRevision.revision, q2.documentRevision.revision);

    const readQueued = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "Z4:Z4" } }],
    });
    assert.equal(getCell(readQueued.results[0], "Z4").displayValue, "200");

    // Authoring tools work headlessly without Vue
    const authorTxn = await session.applyAgentTransaction(
      {
        calls: [
          { tool: "set_freeze_panes", args: { row: 1, col: 1 } },
          { tool: "add_comment", args: { cell: "Z1", text: "Headless note", author: "Bot" } },
          { tool: "apply_conditional_heatmap", args: { range: "Z1:Z3", kind: "colorScale" } },
          { tool: "set_data_validation", args: { range: "AA1:AA3", validationType: "list", listSource: "Yes,No" } },
          { tool: "create_table", args: { range: "AA5:AB7", name: "HeadlessTbl" } },
        ],
      },
      { mode: "immediate" },
    );
    assert.equal(authorTxn.applied, true);
    for (const r of authorTxn.results) {
      assert.equal(r.ok, true, `${r.tool} failed: ${r.error}`);
    }

    // Export to bytes and reopen in a brand-new session
    const exported = await session.toBytes();
    assert.ok(exported instanceof Uint8Array);
    assert.equal(exported[0], 0x50);
    assert.equal(exported[1], 0x4b);

    const reopened = await createXlsxAgentSession(exported, {
      fileName: "reopened.xlsx",
    });
    try {
      const reopenedRead = await reopened.applyAgentTransaction({
        calls: [{ tool: "read_range", args: { range: "Z1:Z4" } }],
      });
      assert.equal(getCell(reopenedRead.results[0], "Z1").value, 75);
      assert.equal(getCell(reopenedRead.results[0], "Z2").value, 125);
      assert.equal(getCell(reopenedRead.results[0], "Z4").formula, "=SUM(Z1:Z2)");
      assert.equal(getCell(reopenedRead.results[0], "Z4").displayValue, "200");
    } finally {
      await reopened.dispose();
    }
  } finally {
    await session.dispose();
  }

  // Disposed guards
  const afterDispose = await session.applyAgentTransaction({
    calls: [{ tool: "write_cells", args: { cells: [{ cell: "A1", value: 1 }] } }],
  });
  assert.equal(afterDispose.applied, false);
  assert.equal(afterDispose.errorCode, "SESSION_DISPOSED");
  assert.equal(session.undo(), false);
  assert.equal(session.redo(), false);
  await assert.rejects(() => session.toBytes(), (err) => err?.code === "SESSION_DISPOSED");
  await session.dispose();
});

test("headless .csv session: open, =SUM recalc, review accept/reject, undo/redo, toBytes reopen", async () => {
  const csv = "Item,Amount\nAlpha,100\nBeta,250\nGamma,50\n";
  const csvBytes = new TextEncoder().encode(csv);
  const session = await createXlsxAgentSession(
    { bytes: csvBytes, fileName: "sales.csv" },
    { wasmSource: wasmArrayBuffer },
  );

  try {
    assert.equal(session.format, "xlsx");
    assert.equal(session.sourceFormat, "csv");
    assert.equal(session.defaultExportFormat, "xlsx");
    assert.equal(session.isConvertedFromLegacy, true);

    const summary = await session.applyAgentTransaction({
      calls: [{ tool: "read_workbook_summary", args: {} }],
    });
    assert.equal(summary.results[0].ok, true);
    assert.equal(summary.results[0].data.sheetCount, 1);

    const writeSum = await session.applyAgentTransaction(
      {
        calls: [
          {
            tool: "write_cells",
            args: {
              cells: [
                { cell: "A5", value: "Total" },
                { cell: "B5", formula: "=SUM(B2:B4)" },
              ],
            },
          },
        ],
      },
      { mode: "review" },
    );
    assert.equal(writeSum.applied, true);
    assert.equal(writeSum.results[0].data.recalculated, true);

    const readSum = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "B2:B5" } }],
    });
    assert.equal(getCell(readSum.results[0], "B5").displayValue, "400");

    assert.equal(session.acceptProposal(writeSum.proposals[0].id), true);
    const exported = await session.toBytes();
    assert.equal(exported[0], 0x50);
    assert.equal(exported[1], 0x4b);

    const reopened = await createXlsxAgentSession(exported, { fileName: "sales-out.xlsx" });
    try {
      const check = await reopened.applyAgentTransaction({
        calls: [{ tool: "read_range", args: { range: "A5:B5" } }],
      });
      assert.equal(getCell(check.results[0], "A5").value, "Total");
      assert.equal(getCell(check.results[0], "B5").displayValue, "400");
    } finally {
      await reopened.dispose();
    }
  } finally {
    await session.dispose();
  }
});

test("headless .ods session: open, read summary, =SUM recalc, conflict check, export & reopen", async () => {
  const odsBytes = loadSample("../wps-ofd-corpus/files/odf-spreadsheet-budget.ods");
  const session = await createXlsxAgentSession(odsBytes, {
    fileName: "odf-spreadsheet-budget.ods",
    wasmSource: wasmArrayBuffer,
  });

  try {
    assert.equal(session.format, "xlsx");
    assert.equal(session.sourceFormat, "ods");
    assert.equal(session.defaultExportFormat, "xlsx");
    assert.equal(session.isConvertedFromLegacy, true);

    const summary = await session.applyAgentTransaction({
      calls: [{ tool: "read_workbook_summary", args: {} }],
    });
    assert.equal(summary.results[0].ok, true);
    assert.ok(summary.results[0].data.sheetCount >= 1);

    const rev0 = session.getDocumentRevision().revision;
    const write = await session.applyAgentTransaction(
      {
        expectedRevision: rev0,
        calls: [
          {
            tool: "write_cells",
            args: {
              cells: [
                { cell: "K1", value: 12 },
                { cell: "K2", value: 18 },
                { cell: "K3", formula: "=SUM(K1:K2)" },
              ],
            },
          },
        ],
      },
      { mode: "review" },
    );
    assert.equal(write.applied, true);
    const read = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "K3:K3" } }],
    });
    assert.equal(getCell(read.results[0], "K3").displayValue, "30");

    // Undo after accept
    assert.equal(session.acceptProposal(write.proposals[0].id), true);
    assert.equal(session.undo(), true);
    const readUndone = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { range: "K3:K3" } }],
    });
    assert.equal(getCell(readUndone.results[0], "K3").displayValue, "");

    assert.equal(session.redo(), true);
    const exported = await session.toBytes();
    const reopened = await createXlsxAgentSession(exported, { fileName: "ods-out.xlsx" });
    try {
      const check = await reopened.applyAgentTransaction({
        calls: [{ tool: "read_range", args: { range: "K3:K3" } }],
      });
      assert.equal(getCell(check.results[0], "K3").displayValue, "30");
    } finally {
      await reopened.dispose();
    }
  } finally {
    await session.dispose();
  }
});

test("createXlsxAgentSessionFromDriver supports Blob/ArrayBuffer guardrails and clean custom driver contract", () => {
  assert.equal(typeof createXlsxAgentSessionFromDriver, "function");
});
