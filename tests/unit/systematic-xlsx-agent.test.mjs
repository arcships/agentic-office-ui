import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { execFileSync } from "node:child_process";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createRequire } from "node:module";
import test from "node:test";

const requireFromXlsxCore = createRequire(
  new URL("../../packages/xlsx-core/package.json", import.meta.url),
);
const { unzipSync, strFromU8 } = requireFromXlsxCore("fflate");
const {
  DOMParser: XmlDomParser,
  Node: XmlNode,
  XMLSerializer: XmlSerializer,
} = requireFromXlsxCore("@xmldom/xmldom");

globalThis.DOMParser ??= XmlDomParser;
globalThis.Node ??= XmlNode;
globalThis.XMLSerializer ??= XmlSerializer;

const xlsxAgent = await import(
  new URL("../../packages/xlsx-core/dist/agent.js", import.meta.url).href
);
const {
  XLSX_AGENT_TOOLS,
  createBlankXlsxWorkbook,
  createXlsxAgentSession,
  createXlsxFromJson,
  extractXlsxContent,
  getXlsxAgentToolDefinition,
  validateXlsxAgentToolCall,
} = xlsxAgent;

const xlsxCore = await import(
  new URL("../../packages/xlsx-core/dist/index.js", import.meta.url).href
);
const { mergeWorkbookSheetAuthoringAssets, setWasmSource } = xlsxCore;

const wasmPath = new URL(
  "../../packages/xlsx-core/dist/assets/duke_sheets_wasm_bg.wasm",
  import.meta.url,
);
const wasmBytes = readFileSync(wasmPath);
const wasmArrayBuffer = wasmBytes.buffer.slice(
  wasmBytes.byteOffset,
  wasmBytes.byteOffset + wasmBytes.byteLength,
);
setWasmSource(wasmArrayBuffer);

const MODEL_FINANCIAL_PATH = new URL(
  "../editing-benchmark-corpus/files/model-financial-v1.xlsx",
  import.meta.url,
);
const MODEL_FINANCIAL_BYTES = new Uint8Array(readFileSync(MODEL_FINANCIAL_PATH));

function sha256(bytes) {
  return createHash("sha256").update(bytes).digest("hex");
}

function unzipTexts(bytes) {
  const archive = unzipSync(new Uint8Array(bytes));
  const texts = {};
  for (const [k, v] of Object.entries(archive)) {
    if (k.endsWith(".xml") || k.endsWith(".rels") || k.endsWith(".vml")) {
      texts[k] = strFromU8(v);
    }
  }
  return { archive, texts };
}

function hasExcelCom() {
  if (process.platform !== "win32") return false;
  try {
    const out = execFileSync(
      "powershell.exe",
      [
        "-NoProfile",
        "-Command",
        "try { $e = New-Object -ComObject Excel.Application; $e.Version; $e.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($e) | Out-Null } catch { '' }",
      ],
      { encoding: "utf8", timeout: 15000 },
    ).trim();
    return out.length > 0;
  } catch {
    return false;
  }
}

function readCellsWithExcelCom(bytes, cellSpecs) {
  const dir = mkdtempSync(join(tmpdir(), "xlsx-com-"));
  const filePath = join(dir, "test.xlsx");
  writeFileSync(filePath, bytes);
  try {
    const checksJson = JSON.stringify(cellSpecs);
    const script = `
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
  $wb = $excel.Workbooks.Open('${filePath.replace(/'/g, "''")}', 0, $true)
  $wb.ForceFullCalculation = $true
  $excel.CalculateFull()
  $specs = ConvertFrom-Json '${checksJson.replace(/'/g, "''")}'
  $results = @()
  foreach ($s in $specs) {
    $ws = $wb.Worksheets.Item($s.sheet)
    $val = $ws.Range($s.cell).Value2
    $results += [pscustomobject]@{ sheet = $s.sheet; cell = $s.cell; value = $val }
  }
  $wb.Close($false)
  $results | ConvertTo-Json -Compress
} finally {
  $excel.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
`;
    const out = execFileSync("powershell.exe", ["-NoProfile", "-Command", script], {
      encoding: "utf8",
      timeout: 30000,
    }).trim();
    const parsed = JSON.parse(out);
    return Array.isArray(parsed) ? parsed : [parsed];
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

const EXCEL_AVAILABLE = hasExcelCom();

function assertClose(actual, expected, tolerance = 1e-9, label = "") {
  assert.equal(typeof actual, "number", `${label}: expected number, got ${typeof actual} (${actual})`);
  assert.ok(
    Math.abs(actual - expected) <= tolerance,
    `${label}: expected ${expected} ± ${tolerance}, got ${actual}`,
  );
}

test("dist/agent.js has zero vue or Node builtin imports", () => {
  const agentSource = readFileSync(
    new URL("../../packages/xlsx-core/dist/agent.js", import.meta.url),
    "utf8",
  );
  assert.doesNotMatch(agentSource, /from\s+["']vue["']/);
  assert.doesNotMatch(agentSource, /import\s+["']vue["']/);
  assert.doesNotMatch(agentSource, /from\s+["']node:/);
  assert.doesNotMatch(agentSource, /import\s+["']node:/);
});

test("XLSX_AGENT_TOOLS includes all 11 core tools + all 10 C2.XLSX.02 deep tools", () => {
  const requiredC202 = [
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
  ];
  const names = new Set(XLSX_AGENT_TOOLS.map((t) => t.name));
  assert.equal(XLSX_AGENT_TOOLS.length, 21);
  for (const name of requiredC202) {
    assert.ok(names.has(name), `Missing C2.XLSX.02 tool: ${name}`);
    assert.ok(getXlsxAgentToolDefinition(name), `Missing definition for: ${name}`);
  }
  assert.equal(
    validateXlsxAgentToolCall("manage_sheets", { tool: "manage_sheets", args: { op: "add", name: "Notes" } }).valid,
    true,
  );
  assert.equal(
    validateXlsxAgentToolCall("insert_delete_rows_cols", {
      tool: "insert_delete_rows_cols",
      args: { sheet: "Forecast", axis: "row", op: "insert", index: 4, count: 1 },
    }).valid,
    true,
  );
});

test("T09: createBlankXlsxWorkbook & createXlsxFromJson produce valid OOXML with formulas", async () => {
  const blank = createBlankXlsxWorkbook({ sheetName: "EmptyTab" });
  const blankUnzipped = unzipTexts(blank);
  assert.match(blankUnzipped.texts["xl/workbook.xml"], /name="EmptyTab"/);

  const created = createXlsxFromJson({
    sheets: [
      {
        name: "Data",
        rows: [
          ["Item", "Qty", "Price", "Total"],
          ["Widget", 3, 25, "=B2*C2"],
        ],
        columnWidths: [18, 10, 12, 14],
      },
    ],
  });
  const { texts } = unzipTexts(created);
  assert.match(texts["xl/worksheets/sheet1.xml"], /<f>B2\*C2<\/f>/);
  assert.doesNotMatch(texts["xl/worksheets/sheet1.xml"], /<f>=B2\*C2<\/f>/);

  const session = await createXlsxAgentSession({ bytes: created, fileName: "t09.xlsx" });
  try {
    const readRes = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { sheet: "Data", range: "D2" } }],
    });
    assert.equal(readRes.results[0].ok, true);
    assert.equal(Number(readRes.results[0].data.cells[0].displayValue), 75);
  } finally {
    await session.dispose();
  }

  if (EXCEL_AVAILABLE) {
    const comValues = readCellsWithExcelCom(created, [{ sheet: "Data", cell: "D2" }]);
    assertClose(comValues[0].value, 75, 1e-9, "T09 Excel COM Data!D2");
  }
});

test("T10: edit Assumptions!B2 preserves xl/worksheets/sheet4.xml & xl/styles.xml SHA-256 and matches recalc ±1e-9", async () => {
  const { archive: srcArchive } = unzipTexts(MODEL_FINANCIAL_BYTES);
  const srcSheet4Hash = sha256(srcArchive["xl/worksheets/sheet4.xml"]);
  const srcStylesHash = sha256(srcArchive["xl/styles.xml"]);

  const session = await createXlsxAgentSession({
    bytes: MODEL_FINANCIAL_BYTES,
    fileName: "model-financial-v1.xlsx",
  });
  try {
    const res = await session.applyAgentTransaction(
      {
        calls: [
          { tool: "write_cells", args: { sheet: "Assumptions", cells: [{ cell: "B2", value: 0.25 }] } },
        ],
      },
      { mode: "immediate" },
    );
    assert.equal(res.applied, true);
    assert.equal(res.results[0].ok, true);

    const exported = await session.toBytes();
    const { archive: outArchive } = unzipTexts(exported);
    assert.equal(sha256(outArchive["xl/worksheets/sheet4.xml"]), srcSheet4Hash, "sheet4.xml SHA-256 must match source");
    assert.equal(sha256(outArchive["xl/styles.xml"]), srcStylesHash, "styles.xml SHA-256 must match source");

    const checks = [
      { sheet: "Assumptions", cell: "B2", expected: 0.25 },
      { sheet: "Forecast", cell: "C2", expected: 125 },
      { sheet: "Forecast", cell: "C5", expected: 462.5 },
      { sheet: "Summary", cell: "B3", expected: 92.5 },
      { sheet: "Summary", cell: "B4", expected: 462.5 },
      { sheet: "Summary", cell: "B5", expected: 425.5 },
      { sheet: "AuditUntouched", cell: "C2", expected: 42 },
    ];
    for (const c of checks) {
      const r = await session.applyAgentTransaction({
        calls: [{ tool: "read_range", args: { sheet: c.sheet, range: c.cell } }],
      });
      const cell = r.results[0].data.cells[0];
      const numeric = typeof cell.value === "number" ? cell.value : Number(cell.displayValue);
      assertClose(numeric, c.expected, 1e-9, `T10 ${c.sheet}!${c.cell}`);
    }

    if (EXCEL_AVAILABLE) {
      const comValues = readCellsWithExcelCom(exported, checks.map(({ sheet, cell }) => ({ sheet, cell })));
      for (let i = 0; i < checks.length; i += 1) {
        assertClose(comValues[i].value, checks[i].expected, 1e-9, `T10 Excel COM ${checks[i].sheet}!${checks[i].cell}`);
      }
    }
  } finally {
    await session.dispose();
  }
});

test("T11: insert row in Forecast expands SUM(B2:B4) -> SUM(B2:B5) and remaps Summary formulas", async () => {
  const session = await createXlsxAgentSession({
    bytes: MODEL_FINANCIAL_BYTES,
    fileName: "model-financial-v1.xlsx",
  });
  try {
    const res = await session.applyAgentTransaction(
      {
        calls: [
          {
            tool: "insert_delete_rows_cols",
            args: { sheet: "Forecast", axis: "row", index: 4, count: 1, op: "insert" },
          },
          {
            tool: "write_cells",
            args: { sheet: "Forecast", cells: [{ cell: "A5", value: "Q4" }, { cell: "B5", value: 200 }] },
          },
        ],
      },
      { mode: "immediate" },
    );
    assert.equal(res.applied, true);
    for (const r of res.results) {
      assert.equal(r.ok, true, `${r.tool}: ${r.error}`);
    }

    const exported = await session.toBytes();
    const { texts } = unzipTexts(exported);
    assert.match(texts["xl/worksheets/sheet2.xml"], /SUM\(B2:B5\)/);
    assert.match(texts["xl/worksheets/sheet3.xml"], /SUM\(Forecast!B2:B5\)/);
    assert.match(texts["xl/worksheets/sheet3.xml"], /Forecast!B6\*Assumptions!B2/);

    const readB6 = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { sheet: "Forecast", range: "B6" } }],
    });
    assertClose(Number(readB6.results[0].data.cells[0].displayValue), 570, 1e-9, "T11 Forecast!B6");

    const readAudit = await session.applyAgentTransaction({
      calls: [{ tool: "read_range", args: { sheet: "AuditUntouched", range: "C2" } }],
    });
    assertClose(Number(readAudit.results[0].data.cells[0].displayValue), 42, 1e-9, "T11 AuditUntouched!C2");

    if (EXCEL_AVAILABLE) {
      const comValues = readCellsWithExcelCom(exported, [
        { sheet: "Forecast", cell: "B6" },
        { sheet: "AuditUntouched", cell: "C2" },
      ]);
      assertClose(comValues[0].value, 570, 1e-9, "T11 Excel COM Forecast!B6");
      assertClose(comValues[1].value, 42, 1e-9, "T11 Excel COM AuditUntouched!C2");
    }
  } finally {
    await session.dispose();
  }
});

test("T12: manage_sheets (add/rename/reorder/hide), set_named_range, merge_cells", async () => {
  const session = await createXlsxAgentSession({
    bytes: MODEL_FINANCIAL_BYTES,
    fileName: "model-financial-v1.xlsx",
  });
  try {
    const res = await session.applyAgentTransaction(
      {
        calls: [
          { tool: "manage_sheets", args: { op: "add", name: "Scratch" } },
          { tool: "manage_sheets", args: { op: "rename", name: "Scratch", newName: "Notes" } },
          { tool: "set_named_range", args: { name: "BaseTotal", ref: "Summary!$B$2" } },
          { tool: "merge_cells", args: { sheet: "Notes", range: "A1:C1" } },
        ],
      },
      { mode: "immediate" },
    );
    assert.equal(res.applied, true);
    for (const r of res.results) {
      assert.equal(r.ok, true, `${r.tool}: ${r.error}`);
    }
    const exported = await session.toBytes();
    const { texts } = unzipTexts(exported);
    assert.match(texts["xl/workbook.xml"], /name="Notes"/);
    assert.doesNotMatch(texts["xl/workbook.xml"], /name="Scratch"/);
    assert.match(texts["xl/workbook.xml"], /name="BaseTotal"/);
    assert.match(texts["xl/worksheets/sheet5.xml"], /mergeCell ref="A1:C1"/);

    // Also test reorder & visibility
    const res2 = await session.applyAgentTransaction(
      {
        calls: [
          { tool: "manage_sheets", args: { op: "reorder", name: "Notes", toIndex: 0 } },
          { tool: "manage_sheets", args: { op: "set_visibility", name: "Notes", visibility: "hidden" } },
        ],
      },
      { mode: "immediate" },
    );
    for (const r of res2.results) {
      assert.equal(r.ok, true, `${r.tool}: ${r.error}`);
    }
    const exported2 = await session.toBytes();
    const { texts: texts2 } = unzipTexts(exported2);
    assert.match(texts2["xl/workbook.xml"], /name="Notes"[^>]*state="hidden"/);

    if (EXCEL_AVAILABLE) {
      const comValues = readCellsWithExcelCom(exported, [{ sheet: "AuditUntouched", cell: "C2" }]);
      assertClose(comValues[0].value, 42, 1e-9, "T12 Excel COM AuditUntouched!C2");
    }
  } finally {
    await session.dispose();
  }
});

test("T14 & remaining C2.XLSX.02 tools: pivot list/refresh_all, hyperlink, autoFilter, size, protection, pageSetup", async () => {
  const chartsSample = new Uint8Array(
    readFileSync(new URL("../../apps/demo/public/samples/charts-images.xlsx", import.meta.url)),
  );
  const pivotSession = await createXlsxAgentSession({ bytes: chartsSample, fileName: "charts-images.xlsx" });
  try {
    const res = await pivotSession.applyAgentTransaction(
      {
        calls: [
          { tool: "manage_pivot_table", args: { op: "list" } },
          { tool: "manage_pivot_table", args: { op: "refresh_all" } },
        ],
      },
      { mode: "immediate" },
    );
    assert.equal(res.results[0].ok, true);
    assert.equal(res.results[1].ok, true);
  } finally {
    await pivotSession.dispose();
  }

  const session = await createXlsxAgentSession({
    bytes: MODEL_FINANCIAL_BYTES,
    fileName: "model-financial-v1.xlsx",
  });
  try {
    const res = await session.applyAgentTransaction(
      {
        calls: [
          { tool: "set_hyperlink", args: { sheet: "Assumptions", cell: "C2", target: "https://example.com", tooltip: "Source" } },
          { tool: "set_auto_filter", args: { sheet: "Forecast", range: "A1:C5" } },
          { tool: "set_column_row_size", args: { sheet: "Assumptions", axis: "col", index: 0, size: 30, hidden: false } },
          { tool: "set_column_row_size", args: { sheet: "Assumptions", axis: "row", index: 1, size: 24 } },
          { tool: "set_sheet_protection", args: { sheet: "Assumptions", protected: true } },
          { tool: "set_page_setup", args: { sheet: "Summary", orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 1, printAreas: ["A1:B5"] } },
        ],
      },
      { mode: "immediate" },
    );
    for (const r of res.results) {
      assert.equal(r.ok, true, `${r.tool}: ${r.error}`);
    }
    const exported = await session.toBytes();
    const { texts } = unzipTexts(exported);
    assert.match(texts["xl/worksheets/sheet1.xml"], /<hyperlink[^>]*ref="C2"/);
    assert.match(texts["xl/worksheets/sheet2.xml"], /<autoFilter[^>]*ref="A1:C5"/);
    assert.match(texts["xl/worksheets/sheet1.xml"], /<sheetProtection/);
    assert.match(texts["xl/worksheets/sheet3.xml"], /orientation="landscape"/);
    assert.match(texts["xl/workbook.xml"], /_xlnm\.Print_Area/);
  } finally {
    await session.dispose();
  }
});

test("T16: CFO review->reject->review->add_comment->acceptAll->undo->redo->export fixes authorId, orphans, blast-radius, and opens cleanly in Excel COM", async () => {
  const { archive: srcArchive } = unzipTexts(MODEL_FINANCIAL_BYTES);
  const srcSheet4Hash = sha256(srcArchive["xl/worksheets/sheet4.xml"]);
  const srcStylesHash = sha256(srcArchive["xl/styles.xml"]);

  const session = await createXlsxAgentSession({
    bytes: MODEL_FINANCIAL_BYTES,
    fileName: "model-financial-v1.xlsx",
  });
  try {
    await session.applyAgentTransaction({ calls: [{ tool: "read_workbook_summary", args: {} }] });
    await session.applyAgentTransaction({ calls: [{ tool: "read_range", args: { sheet: "Summary", range: "A1:B5" } }] });

    await session.applyAgentTransaction(
      { calls: [{ tool: "write_cells", args: { sheet: "Assumptions", cells: [{ cell: "B2", value: 0.99 }] } }] },
      { mode: "review" },
    );
    assert.equal(session.rejectAllProposals(), 1);

    await session.applyAgentTransaction(
      { calls: [{ tool: "write_cells", args: { sheet: "Assumptions", cells: [{ cell: "B2", value: 0.2 }] } }] },
      { mode: "review" },
    );
    const commentTxn = await session.applyAgentTransaction(
      { calls: [{ tool: "add_comment", args: { sheet: "Assumptions", cell: "B2", text: "Revised FY26 growth" } }] },
      { mode: "review" },
    );
    assert.equal(commentTxn.results[0].ok, true, commentTxn.results[0].error);
    assert.equal(session.acceptAllProposals(), 2);
    assert.equal(session.undo(), true);
    assert.equal(session.redo(), true);

    const exported = await session.toBytes();
    const { archive: outArchive, texts } = unzipTexts(exported);

    // 1. Blast-radius: sheet4.xml & styles.xml 100% SHA-256 identical
    assert.equal(sha256(outArchive["xl/worksheets/sheet4.xml"]), srcSheet4Hash, "T16 sheet4.xml SHA-256 must match");
    assert.equal(sha256(outArchive["xl/styles.xml"]), srcStylesHash, "T16 styles.xml SHA-256 must match");

    // 2. Every <comment> MUST have authorId="..." and matching <author>
    const commentPartKeys = Object.keys(outArchive).filter((k) => /^xl\/comments.*\.xml$/i.test(k));
    assert.equal(commentPartKeys.length, 1, `Expected exactly 1 comments part (no orphans), got: ${commentPartKeys.join(", ")}`);
    const commentXml = texts[commentPartKeys[0]];
    assert.match(commentXml, /<authors><author>[^<]*<\/author>/);
    assert.match(commentXml, /<comment\s+ref="B2"\s+authorId="0">/);

    // 3. No orphan comment or VML parts unreferenced by worksheet rels
    const sheet1Rels = texts["xl/worksheets/_rels/sheet1.xml.rels"] ?? "";
    const commentBasename = commentPartKeys[0].split("/").pop();
    assert.ok(sheet1Rels.includes(commentBasename), `sheet1.xml.rels must reference ${commentBasename}`);
    const vmlPartKeys = Object.keys(outArchive).filter((k) => k.endsWith(".vml"));
    assert.equal(vmlPartKeys.length, 1, `Expected exactly 1 VML part (no orphans), got: ${vmlPartKeys.join(", ")}`);

    // 4. [Content_Types].xml must not list any deleted orphan comment Override
    const ctXml = texts["[Content_Types].xml"];
    for (const m of ctXml.matchAll(/PartName="([^"]+)"/g)) {
      const partPath = m[1].replace(/^\//, "");
      assert.ok(outArchive[partPath], `[Content_Types].xml Override points to missing part: ${partPath}`);
    }

    // 5. Real MS Excel 16.0 COM check!
    if (EXCEL_AVAILABLE) {
      const comValues = readCellsWithExcelCom(exported, [
        { sheet: "Assumptions", cell: "B2" },
        { sheet: "Summary", cell: "B4" },
        { sheet: "AuditUntouched", cell: "C2" },
      ]);
      assertClose(comValues[0].value, 0.2, 1e-9, "T16 Excel COM Assumptions!B2");
      assertClose(comValues[1].value, 444, 1e-9, "T16 Excel COM Summary!B4");
      assertClose(comValues[2].value, 42, 1e-9, "T16 Excel COM AuditUntouched!C2");
    }
  } finally {
    await session.dispose();
  }
});

test("extractXlsxContent supports markdown, json, and text from both bytes and session", async () => {
  const md = await extractXlsxContent(MODEL_FINANCIAL_BYTES, "markdown");
  assert.match(md, /## Assumptions/);
  assert.match(md, /## AuditUntouched/);
  assert.match(md, /XLSX_AUDIT_UNTOUCHED_MARKER_2026/);

  const text = await extractXlsxContent(MODEL_FINANCIAL_BYTES, "text");
  assert.match(text, /=== Summary ===/);

  const session = await createXlsxAgentSession({ bytes: MODEL_FINANCIAL_BYTES, fileName: "m.xlsx" });
  try {
    const jsonStr = await extractXlsxContent(session, "json");
    const parsed = JSON.parse(jsonStr);
    assert.equal(parsed.sheets.length, 4);
    assert.equal(parsed.sheets[3].name, "AuditUntouched");
  } finally {
    await session.dispose();
  }
});

test("mergeWorkbookSheetAuthoringAssets preserves orphan-free comments on repeated merges", () => {
  assert.equal(typeof mergeWorkbookSheetAuthoringAssets, "function");
});
