import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { test } from "node:test";
import { pathToFileURL } from "node:url";

const requireFromXlsxCore = createRequire(
  new URL("../../packages/xlsx-core/package.json", import.meta.url),
);
const { strFromU8, strToU8, unzipSync, zipSync } = await import(
  pathToFileURL(requireFromXlsxCore.resolve("fflate")).href
);
const {
  DOMParser: XmlDomParser,
  Node: XmlNode,
  XMLSerializer: XmlSerializer,
} = requireFromXlsxCore("@xmldom/xmldom");
globalThis.DOMParser ??= XmlDomParser;
globalThis.Node ??= XmlNode;
globalThis.XMLSerializer ??= XmlSerializer;
// Self-reference through this package's own exports: the tests always load the
// build that belongs to this checkout, never a linked copy from elsewhere.
const core = await import(
  pathToFileURL(requireFromXlsxCore.resolve("@arcships/xlsx-core")).href
);
const runtimeEntry = await import(
  pathToFileURL(requireFromXlsxCore.resolve("@arcships/xlsx-core/runtime")).href
);
const samples = new URL("../../apps/demo/public/samples/", import.meta.url);

function bytesFromFile(name) {
  return new Uint8Array(readFileSync(new URL(name, samples)));
}

const XML_PREFIX = String.raw`(?:[\w.-]+:)?`;
const SERIES_XML_PATTERN = new RegExp(
  `<${XML_PREFIX}ser>([\\s\\S]*?)</${XML_PREFIX}ser>`,
);
const SERIES_TITLE_XML_PATTERN = new RegExp(
  `<${XML_PREFIX}tx>[\\s\\S]*?</${XML_PREFIX}tx>`,
);

function bytesWithoutFirstChartSeriesTitle(name, chartPath = "xl/charts/chart1.xml") {
  const archive = unzipSync(bytesFromFile(name));
  const chartXml = strFromU8(archive[chartPath]);
  let removed = false;
  const withoutTitle = chartXml.replace(SERIES_XML_PATTERN, (seriesXml) => {
    const next = seriesXml.replace(SERIES_TITLE_XML_PATTERN, "");
    removed = next !== seriesXml;
    return next;
  });
  assert.equal(removed, true, "fixture chart series must contain a tx title");
  archive[chartPath] = strToU8(withoutTitle);
  return zipSync(archive);
}

function resolvePackagePart(relsPath, target) {
  if (target.startsWith("/")) {
    return target.slice(1);
  }

  const ownerPath = relsPath === "_rels/.rels"
    ? ""
    : relsPath.replace(/\/_rels\/([^/]+)\.rels$/, "/$1");
  const baseDir = ownerPath.split("/").slice(0, -1).join("/");
  const resolved = new URL(
    target,
    `https://xlsx.invalid/${baseDir ? `${baseDir}/` : ""}`,
  );
  return resolved.pathname.replace(/^\/+/, "");
}

const wasmPath = requireFromXlsxCore.resolve(
  "@arcships/xlsx-core/assets/duke_sheets_wasm_bg.wasm",
);
const wasmBytes = readFileSync(wasmPath);
core.setWasmSource(
  wasmBytes.buffer.slice(
    wasmBytes.byteOffset,
    wasmBytes.byteOffset + wasmBytes.byteLength,
  ),
);
const wasm = await core.getSheetsWasmModule();

class ControlledXlsxWorker {
  constructor({ respond = true, throwOnPost = false } = {}) {
    this.respond = respond;
    this.throwOnPost = throwOnPost;
    this.listeners = new Map();
    this.terminated = false;
    this.terminateCount = 0;
    this.messages = [];
  }

  addEventListener(type, listener) {
    this.listeners.set(type, [...(this.listeners.get(type) || []), listener]);
  }

  removeEventListener(type, listener) {
    this.listeners.set(
      type,
      (this.listeners.get(type) || []).filter((item) => item !== listener),
    );
  }

  emit(type, event) {
    for (const listener of [...(this.listeners.get(type) || [])]) {
      listener(event);
    }
  }

  listenerCount(type) {
    return (this.listeners.get(type) || []).length;
  }

  postMessage(message) {
    if (this.throwOnPost) {
      throw new Error("postMessage failed");
    }
    this.messages.push(message);
    if (!this.respond) return;
    const delay = message.payload?.col === 0 ? 30 : 0;
    setTimeout(() => {
      if (this.terminated) return;
      const result = {
        displayValue: `column-${message.payload?.col}`,
        formula: `formula-${message.payload?.col}`,
      };
      for (const listener of this.listeners.get("message") || []) {
        listener({ data: { id: message.id, success: true, result } });
      }
    }, delay);
  }

  terminate() {
    if (!this.terminated) {
      this.terminateCount += 1;
    }
    this.terminated = true;
  }
}

class ControlledAbortSignal {
  constructor({ aborted = false } = {}) {
    this.aborted = aborted;
    this.listeners = new Set();
    this.addCount = 0;
    this.removeCount = 0;
  }

  addEventListener(type, listener) {
    if (type !== "abort") return;
    this.addCount += 1;
    this.listeners.add(listener);
  }

  removeEventListener(type, listener) {
    if (type !== "abort") return;
    this.removeCount += 1;
    this.listeners.delete(listener);
  }

  abort() {
    if (this.aborted) return;
    this.aborted = true;
    for (const listener of [...this.listeners]) {
      listener();
    }
  }

  get listenerCount() {
    return this.listeners.size;
  }
}

test("XLSX parses a normal workbook fixture", () => {
  const workbook = wasm.Workbook.fromBytes(bytesFromFile("financial-model.xlsx"));
  assert.ok(workbook.sheetCount > 0);
  assert.ok(workbook.sheetNames.length > 0);
  const sheet = workbook.getSheet(0);
  assert.ok(sheet.usedRange());
  workbook.free();
});

test("XLSB uses the workbook parser while skipping XLSX-only XML enrichment", () => {
  const workbook = wasm.Workbook.fromCsvString("name,amount\nAlice,12\n");
  try {
    const bytes = workbook.saveXlsbBytes();
    assert.equal(core.validateXlsxArchive(bytes).sourceFormat, "xlsb");
    const parsed = wasm.Workbook.fromBytes(bytes);
    try {
      assert.equal(parsed.sheetCount, 1);
    } finally {
      parsed.free();
    }
  } finally {
    workbook.free();
  }
});

test("XLSX structure parser exposes real table definitions for sorting", () => {
  const assets = core.parseWorkbookStructureAssets(bytesFromFile("sales-table.xlsx"));
  const tables = core.normalizeWorkbookTableMetadata(
    assets.tableMetadataByWorkbookSheetIndex[0] ?? [],
  );
  assert.equal(tables.length, 1);
  assert.equal(tables[0].name, "SalesRecords");
  assert.equal(tables[0].reference, "A1:H181");
  assert.deepEqual(tables[0].start, { row: 0, col: 0 });
  assert.deepEqual(tables[0].end, { row: 180, col: 7 });
  assert.deepEqual(tables[0].columns.map((column) => column.name), [
    "Region", "Rep", "Product", "Month", "Units", "Unit Price", "Revenue", "Notes",
  ]);
});

test("XLSX resolves a chartsheet drawing into a renderable chart", () => {
  const bytes = bytesFromFile("charts-images.xlsx");
  const structure = core.parseWorkbookStructureAssets(bytes);
  assert.deepEqual(structure.sheetStatesByWorkbookSheetIndex[0]?.mergedRegions, [{
    start: { row: 6, col: 0 },
    end: { row: 7, col: 2 },
  }]);
  const workbook = wasm.Workbook.fromBytes(bytes);
  try {
    const imageAssets = core.parseWorkbookChartStyleAssets(bytes);
    const assets = core.loadWorkbookChartAssets(
      workbook,
      imageAssets,
      new Map([[0, 0]]),
    );
    assert.equal(assets.chartsheets.length, 1);
    const chartsheet = assets.chartsheets[0];
    assert.equal(chartsheet.name, "Revenue Chart");
    assert.equal(chartsheet.chartPath, "xl/charts/chart2.xml");
    assert.equal(chartsheet.charts?.length, 1);
    const chart = chartsheet.charts[0];
    assert.deepEqual(chartsheet.chartIds, [chart.id]);
    assert.equal(chart.chartType, "ColumnClustered");
    assert.equal(chart.title, "Revenue by Quarter");
    assert.equal(chart.editable, false);
    assert.deepEqual(chart.series[0].categories, ["Q1", "Q2", "Q3", "Q4"]);
    assert.deepEqual(chart.series[0].values, [120000, 145000, 168000, 210000]);
  } finally {
    workbook.free();
  }
});

test("XLSX loads chart workbooks whose series have no tx title", () => {
  const bytes = bytesWithoutFirstChartSeriesTitle("charts-images.xlsx");
  const workbook = wasm.Workbook.fromBytes(bytes);
  try {
    const imageAssets = core.parseWorkbookChartStyleAssets(bytes);
    const assets = core.loadWorkbookChartAssets(
      workbook,
      imageAssets,
      new Map([[0, 0]]),
    );
    const charts = assets.chartsByWorkbookSheetIndex[0] ?? [];
    assert.equal(charts.length, 1);
    const chart = charts[0];
    assert.equal(chart.chartType, "ColumnClustered");
    assert.equal(chart.series.length, 1);
    assert.equal(chart.series[0].name, undefined);
    assert.deepEqual(chart.series[0].categories, ["Q1", "Q2", "Q3", "Q4"]);
    assert.deepEqual(chart.series[0].values, [120000, 145000, 168000, 210000]);
  } finally {
    workbook.free();
  }
});

test("XLSX rejects empty and corrupted input", () => {
  assert.throws(
    () => wasm.Workbook.fromBytes(new Uint8Array()),
    /Unable to detect file format/,
  );
  assert.throws(
    () => wasm.Workbook.fromBytes(bytesFromFile("corrupted.xlsx")),
    /Unable to detect file format/,
  );
});

test("XLSX roundtrip preserves values, formula, calculation and cell style", () => {
  const workbook = new wasm.Workbook();
  const sheetIndex = workbook.addSheet("Unit Roundtrip");
  const sheet = workbook.getSheet(sheetIndex);
  sheet.setCell("A1", "roundtrip");
  sheet.setCell("B1", 2);
  sheet.setFormula("C1", "=B1*3");
  sheet.setCellStyle("B1", {
    font: {
      bold: true,
      color: { colorType: "rgb", hex: "FF0000" },
    },
    numberFormat: { formatType: "custom", formatString: "0.00" },
  });
  workbook.calculate();

  const exported = workbook.saveXlsxBytes();
  assert.ok(exported.byteLength > 0);
  const reloaded = wasm.Workbook.fromBytes(exported);
  const reloadedSheet = reloaded.getSheetByName("Unit Roundtrip");
  assert.equal(reloadedSheet.getCell("A1").toString(), "roundtrip");
  assert.equal(reloadedSheet.getFormulaAt(0, 2), "=B1*3");
  assert.equal(reloadedSheet.getCalculatedValue("C1").toString(), "6");
  assert.equal(reloadedSheet.getFormattedValue("B1"), "2.00");
  const style = reloadedSheet.getCellStyle("B1");
  assert.equal(style.font.bold, true);
  assert.equal(style.font.color.hex, "FFFF0000");
  assert.equal(style.numberFormat.formatString, "0.00");

  reloaded.free();
  workbook.free();
});

test("XLSX styles expose number formats for custom and built-in ids", () => {
  const workbook = new wasm.Workbook();
  const sheet = workbook.getSheet(0);
  sheet.setCell("A1", 1234.5);
  sheet.setCell("B1", 1234.5);
  sheet.setCell("C1", 45306);
  sheet.setCellStyle("A1", {
    numberFormat: { formatType: "custom", formatString: "[$-407]#,##0.00" },
  });
  sheet.setCellStyle("B1", { numberFormat: { formatType: "builtin", id: 14 } });
  sheet.free();

  const bytes = workbook.saveXlsxBytes();
  workbook.free();

  const structure = core.parseWorkbookStructureAssets(bytes);
  const formats = Object.values(structure.styleById).map((style) => style.numberFormat);
  assert.ok(
    formats.some((format) => format?.formatType === "custom" && format.formatString === "[$-407]#,##0.00"),
    "a custom numFmtId keeps its format code",
  );
  assert.ok(
    formats.some((format) => format?.formatType === "builtin" && format.id === 14),
    "a built-in numFmtId is recorded so the renderer can resolve it",
  );
  assert.ok(
    formats.some((format) => format === undefined),
    "General styles stay lean",
  );
});

test("XLSX stored column widths use Excel's point-based grid conversion", () => {
  // The reference viewer lays the grid out from `<col width>` counts of the
  // default font's digit: width × digitWidth(pt) points, then × 4/3 to pixels.
  // Without a canvas the digit falls back to Excel's 6 pt, which is what these
  // assertions pin.
  assert.equal(core.measureOfficeDigitWidthPt(undefined, undefined), 6, "no canvas keeps Excel's 6 pt digit");

  assert.equal(core.resolveOfficeColumnWidthPixels(18, 6), 144, 'width="18" is a 144 px column');
  assert.equal(core.resolveOfficeColumnWidthPixels(8.43, 6), 68, "a stored default width goes through the same conversion");
  assert.equal(
    core.resolveOfficeDefaultColumnWidthPixels({ baseColWidth: 8 }, 6),
    (8 * 6 + 5) * (4 / 3),
    'a sheet with only baseColWidth="8" gets the 70.67 px Excel gutter column',
  );
  assert.equal(
    core.resolveOfficeDefaultColumnWidthPixels({ defaultColWidth: 8.43, baseColWidth: 8 }, 6),
    68,
    "an explicit defaultColWidth wins over baseColWidth",
  );
  assert.equal(
    core.resolveOfficeDefaultColumnWidthPixels({}, 6),
    (8 * 6 + 5) * (4 / 3),
    "a sheet without either attribute falls back to Excel's 8-character default",
  );
});

test("XLSX sheet state carries the office column metrics of the fixture", () => {
  const bytes = bytesFromFile("financial-model.xlsx");
  const archive = unzipSync(bytes);
  const state = core.parseSheetState(archive, "xl/worksheets/sheet1.xml", {});
  assert.ok(state, "the worksheet parses");
  assert.equal(state.columnDigitWidthPt, 6, "the default font's digit width is recorded in points");
  assert.equal(
    state.defaultColWidthPx,
    (8 * 6 + 5) * (4 / 3),
    "row 5+ columns use the baseColWidth default instead of the engine's synthetic 8.43",
  );
  assert.equal(state.colWidthOverridesPx[0], 144, 'the fixture width="18" columns are 144 px');
  assert.deepEqual(
    [0, 1, 2, 3].map((col) => state.colWidthOverridesPx[col]),
    [144, 144, 144, 144],
    "every explicit column width uses the office conversion",
  );
});

test("XLSX export keeps chart parts, chart relationships and chart edits", () => {
  const bytes = bytesFromFile("charts-images.xlsx");
  const workbook = wasm.Workbook.fromBytes(bytes);
  const imageAssets = core.parseWorkbookImageAssets(bytes);
  const chartAssets = core.loadWorkbookChartAssets(
    workbook,
    imageAssets,
    new Map([[0, 0]]),
  );
  const chart = chartAssets.chartsByWorkbookSheetIndex[0]?.[0];
  assert.ok(chart, "fixture must expose an editable worksheet chart");
  assert.equal(chart.chartPath, "xl/charts/chart1.xml");
  assert.equal(
    core.updateWorkbookChartDefinition(imageAssets, chartAssets, chart.id, {
      title: "Exported chart title",
    }),
    true,
  );

  const sheet = workbook.getSheetByName("Dashboard");
  sheet.setCell("A1", "Edited cell");
  const merged = core.mergeWorkbookImageAssets(
    workbook.saveXlsxBytes(),
    imageAssets,
    imageAssets.sheetOrigins,
  );
  workbook.free();

  const archive = unzipSync(merged);
  assert.ok(archive["xl/charts/chart1.xml"], "worksheet chart part must be exported");
  assert.ok(archive["xl/charts/chart2.xml"], "chartsheet chart part must be exported");
  const drawingPath = Object.keys(archive).find(
    (path) => /^xl\/drawings\/drawing[^/]+\.xml$/.test(path) && /drawingReactXlsx/.test(path),
  );
  assert.ok(drawingPath, "worksheet drawing part must be exported");
  const drawingRelsPath = `xl/drawings/_rels/${drawingPath.split("/").pop()}.rels`;
  assert.ok(archive[drawingRelsPath]);
  assert.ok(archive["xl/media/image1.png"]);
  assert.match(
    strFromU8(archive["xl/charts/chart1.xml"]),
    /Exported chart title/,
  );
  const sheetXml = strFromU8(archive["xl/worksheets/sheet1.xml"]);
  assert.equal(
    (sheetXml.match(/<drawing\b/g) ?? []).length,
    1,
    "a worksheet may contain only one drawing element",
  );
  const sheetRels = strFromU8(archive["xl/worksheets/_rels/sheet1.xml.rels"]);
  assert.equal(
    (sheetRels.match(/Type="[^"]*\/drawing"/g) ?? []).length,
    1,
    "the worksheet must reference its merged drawing exactly once",
  );

  const contentTypes = strFromU8(archive["[Content_Types].xml"]);
  assert.ok(contentTypes.includes(`PartName="/${drawingPath}"`));
  for (const chartPath of ["/xl/charts/chart1.xml", "/xl/charts/chart2.xml"]) {
    assert.ok(
      contentTypes.includes(`PartName="${chartPath}"`),
      `${chartPath} must have a content type override`,
    );
  }
  assert.match(
    contentTypes,
    /ContentType="application\/vnd\.openxmlformats-officedocument\.drawingml\.chart\+xml"/,
  );

  for (const [relsPath, data] of Object.entries(archive)) {
    if (!relsPath.endsWith(".rels")) continue;
    const relsXml = strFromU8(data);
    for (const match of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
      const attributes = match[1];
      if (/TargetMode="External"/.test(attributes)) continue;
      const target = /Target="([^"]*)"/.exec(attributes)?.[1];
      if (!target || target.startsWith("#")) continue;
      const resolved = resolvePackagePart(relsPath, target);
      assert.ok(
        archive[resolved],
        `${relsPath} target ${target} must resolve to ${resolved}`,
      );
    }
  }

  const drawingRels = strFromU8(archive[drawingRelsPath]);
  const chartTarget = /Type="[^"]*\/chart"[^>]*Target="([^"]*)"/.exec(drawingRels)?.[1];
  assert.equal(
    resolvePackagePart(drawingRelsPath, chartTarget ?? ""),
    "xl/charts/chart1.xml",
  );

  const reloaded = wasm.Workbook.fromBytes(merged);
  try {
    assert.equal(
      reloaded.getSheetByName("Dashboard").getCell("A1").toString(),
      "Edited cell",
    );
    const reloadedAssets = core.parseWorkbookImageAssets(merged);
    const reloadedCharts = core.loadWorkbookChartAssets(
      reloaded,
      reloadedAssets,
      new Map([[0, 0]]),
    );
    assert.equal(
      reloadedCharts.chartsByWorkbookSheetIndex[0]?.[0]?.title,
      "Exported chart title",
    );
    assert.equal(reloadedCharts.chartsheets[0]?.chartPath, "xl/charts/chart2.xml");
  } finally {
    reloaded.free();
  }
});

test("XLSX export merges multiple source drawings into one worksheet drawing", () => {
  const bytes = bytesFromFile("charts-images.xlsx");
  const workbook = wasm.Workbook.fromBytes(bytes);
  const imageAssets = core.parseWorkbookImageAssets(bytes);
  const origin = imageAssets.sheetOrigins[0];
  assert.ok(origin?.attachments.length);

  const secondDrawingPath = "xl/drawings/drawingSecond.xml";
  imageAssets.archive[secondDrawingPath] = strToU8(
    '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
    + "<twoCellAnchor><from><col>0</col><colOff>0</colOff><row>0</row><rowOff>0</rowOff></from>"
    + "<to><col>1</col><colOff>0</colOff><row>1</row><rowOff>0</rowOff></to>"
    + "<sp><nvSpPr><cNvPr id=\"77\" name=\"Second object\"/><cNvSpPr/></nvSpPr><spPr/>"
    + "<txBody><a:p xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:r><a:t>Second</a:t></a:r></a:p></txBody>"
    + "</sp><clientData/></twoCellAnchor></wsDr>",
  );
  origin.attachments.push({
    drawingPath: secondDrawingPath,
    drawingRelsPath: null,
    mediaPaths: [],
  });

  const merged = core.mergeWorkbookImageAssets(
    workbook.saveXlsxBytes(),
    imageAssets,
    imageAssets.sheetOrigins,
  );
  workbook.free();

  const archive = unzipSync(merged);
  const sheetXml = strFromU8(archive["xl/worksheets/sheet1.xml"]);
  assert.equal(
    (sheetXml.match(/<drawing\b/g) ?? []).length,
    1,
    "multiple source drawings must still leave one drawing element",
  );

  const sheetRels = strFromU8(archive["xl/worksheets/_rels/sheet1.xml.rels"]);
  assert.equal(
    (sheetRels.match(/Type="[^"]*\/drawing"/g) ?? []).length,
    1,
    "multiple source drawings must still leave one drawing relationship",
  );

  const drawingPaths = Object.keys(archive).filter(
    (path) => /^xl\/drawings\/drawing[^/]+\.xml$/.test(path) && /drawingReactXlsx/.test(path),
  );
  assert.equal(
    drawingPaths.length,
    2,
    "one merged drawing is expected for the worksheet and one for the chartsheet",
  );
  const mergedDrawing = strFromU8(archive["xl/drawings/drawingReactXlsx1.xml"]);
  assert.match(mergedDrawing, /Chart 1/);
  assert.match(mergedDrawing, /Second object/);
  assert.ok(archive["xl/charts/chart1.xml"]);
});

test("XLSX export inserts the merged drawing before later worksheet elements", () => {
  const bytes = bytesFromFile("charts-images.xlsx");
  const workbook = wasm.Workbook.fromBytes(bytes);
  const imageAssets = core.parseWorkbookImageAssets(bytes);
  const saved = workbook.saveXlsxBytes();
  workbook.free();

  const savedArchive = unzipSync(saved);
  const sheetPath = "xl/worksheets/sheet1.xml";
  const savedSheetXml = strFromU8(savedArchive[sheetPath]);
  savedArchive[sheetPath] = strToU8(
    savedSheetXml.replace(
      "</worksheet>",
      '<legacyDrawing r:id="rIdLegacy"/><controls/><tableParts count="0"/><extLst/></worksheet>',
    ),
  );

  const merged = core.mergeWorkbookImageAssets(
    zipSync(savedArchive),
    imageAssets,
    imageAssets.sheetOrigins,
  );
  const sheetXml = strFromU8(unzipSync(merged)[sheetPath]);
  const drawingIndex = sheetXml.indexOf("<drawing");
  assert.ok(drawingIndex >= 0);
  for (const laterElement of ["<legacyDrawing", "<controls", "<tableParts", "<extLst"]) {
    const laterIndex = sheetXml.indexOf(laterElement);
    assert.ok(laterIndex >= 0, `${laterElement} must remain in the sheet`);
    assert.ok(
      drawingIndex < laterIndex,
      "<drawing> must precede legacyDrawing, controls, tableParts and extLst",
    );
  }
});

test("XLSX Worker client matches out-of-order responses to their requests", async () => {
  const worker = new ControlledXlsxWorker();
  const client = new core.XlsxWorkerClient({ createWorker: () => worker });
  const oldRequest = client.getCellSnapshot(0, 0, 0);
  const latestRequest = client.getCellSnapshot(0, 0, 1);
  const [oldResult, latestResult] = await Promise.all([oldRequest, latestRequest]);
  assert.equal(oldResult.displayValue, "column-0");
  assert.equal(latestResult.displayValue, "column-1");
  client.dispose();
  assert.equal(worker.terminated, true);
});

test("XLSX Worker client does not post any pre-cancelled request", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({
    createWorker: () => worker,
    wasmSource: "https://assets.example/worker.wasm",
  });
  const signals = Array.from(
    { length: 4 },
    () => new ControlledAbortSignal({ aborted: true }),
  );

  await Promise.all([
    assert.rejects(
      client.loadWorkbook(new ArrayBuffer(4), false, false, signals[0]),
      (error) => error?.name === "AbortError",
    ),
    assert.rejects(
      client.parseCharts(new ArrayBuffer(4), false, false, signals[1]),
      (error) => error?.name === "AbortError",
    ),
    assert.rejects(
      client.getCellSnapshot(0, 0, 0, signals[2]),
      (error) => error?.name === "AbortError",
    ),
    assert.rejects(
      client.getRowsBatch(0, 0, 10, signals[3]),
      (error) => error?.name === "AbortError",
    ),
  ]);
  assert.equal(worker.messages.length, 0);
  for (const signal of signals) {
    assert.equal(signal.addCount, 0);
    assert.equal(signal.removeCount, 0);
  }

  const next = client.loadWorkbook(new ArrayBuffer(4));
  assert.equal(
    worker.messages[0].payload.wasmSource,
    "https://assets.example/worker.wasm",
  );
  worker.emit("message", {
    data: { id: worker.messages[0].id, success: true, result: {} },
  });
  await next;
  client.dispose();
});

test("XLSX Worker cancellation of a parse terminates the client and rejects every pending request", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({ createWorker: () => worker });
  const cancelledSignal = new ControlledAbortSignal();
  const activeSignal = new ControlledAbortSignal();
  const cancelled = client.loadWorkbook(new ArrayBuffer(4), false, false, cancelledSignal);
  const active = client.getCellSnapshot(0, 0, 1, activeSignal);
  const cancelledMessage = worker.messages[0];
  const activeMessage = worker.messages[1];
  const cancelledRejection = assert.rejects(
    cancelled,
    (error) => error?.name === "AbortError",
  );
  const activeRejection = assert.rejects(
    active,
    (error) => error?.name === "AbortError",
  );

  cancelledSignal.abort();
  await Promise.all([cancelledRejection, activeRejection]);
  assert.equal(cancelledSignal.listenerCount, 0);
  assert.equal(cancelledSignal.removeCount, 1);
  assert.equal(activeSignal.listenerCount, 0);
  assert.equal(activeSignal.removeCount, 1);
  assert.equal(worker.terminated, true);
  assert.equal(worker.terminateCount, 1);

  worker.emit("message", {
    data: {
      id: cancelledMessage.id,
      success: true,
      result: { displayValue: "late", formula: "late" },
    },
  });
  worker.emit("message", {
    data: {
      id: activeMessage.id,
      success: true,
      result: { displayValue: "active", formula: "active" },
    },
  });
  await assert.rejects(
    client.getRowsBatch(0, 0, 1),
    (error) => error?.name === "AbortError",
  );
  client.dispose();
});

test("XLSX Worker aborting one interactive read keeps the worker and other requests alive", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({ createWorker: () => worker });
  const abortedSignal = new ControlledAbortSignal();
  const aborted = client.getRowsBatch(0, 0, 10, abortedSignal);
  const active = client.getCellSnapshot(0, 0, 1);
  const abortedMessage = worker.messages[0];
  const activeMessage = worker.messages[1];

  abortedSignal.abort();
  await assert.rejects(aborted, (error) => error?.name === "AbortError");
  assert.equal(worker.terminated, false, "aborting a read terminated the worker");
  assert.equal(worker.terminateCount, 0);
  assert.deepEqual(
    worker.messages.at(-1),
    { payload: { targetId: abortedMessage.id }, type: "cancel" },
    "the worker was not told to drop the queued read",
  );

  worker.emit("message", {
    data: {
      id: activeMessage.id,
      success: true,
      result: { displayValue: "active", formula: "active" },
    },
  });
  assert.equal((await active).displayValue, "active");

  worker.emit("message", {
    data: { id: abortedMessage.id, success: true, result: null },
  });
  const next = client.getRowsBatch(0, 0, 1);
  const nextMessage = worker.messages.at(-1);
  worker.emit("message", {
    data: { id: nextMessage.id, success: true, result: ["row"] },
  });
  assert.deepEqual(await next, ["row"]);
  client.dispose();
});

test("XLSX Worker parse timeout does not apply to interactive reads", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({
    createWorker: () => worker,
    limits: { maxParseMs: 5 },
  });
  let settled = false;
  const read = client.getRowsBatch(0, 0, 10);
  read.then(
    () => { settled = true; },
    () => { settled = true; },
  );

  await new Promise((resolve) => setTimeout(resolve, 30));
  assert.equal(settled, false, "the interactive read was timed out");
  assert.equal(worker.terminated, false, "the parse budget terminated the worker for a read");

  worker.emit("message", {
    data: { id: worker.messages[0].id, success: true, result: ["row"] },
  });
  assert.deepEqual(await read, ["row"]);
  client.dispose();
});

test("XLSX Worker client keeps the worker alive when a load is superseded", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({ createWorker: () => worker });
  const superseded = client.loadWorkbook(new ArrayBuffer(4));
  const current = client.loadWorkbook(new ArrayBuffer(4));
  const supersededMessage = worker.messages[0];
  const currentMessage = worker.messages[1];

  worker.emit("message", {
    data: {
      id: supersededMessage.id,
      success: false,
      error: { code: "SUPERSEDED", message: "load superseded" },
    },
  });
  await assert.rejects(
    superseded,
    (error) => error?.code === "SUPERSEDED" && error?.name === "XlsxWorkerError",
  );
  assert.equal(worker.terminated, false, "a superseded load terminated the worker");

  worker.emit("message", {
    data: {
      id: currentMessage.id,
      success: true,
      result: {
        chartsByWorkbookSheetIndex: [],
        chartsheets: [],
        formControlsByWorkbookSheetIndex: [],
        imagesByWorkbookSheetIndex: [],
        objectUrls: [],
        shapesByWorkbookSheetIndex: [],
        sheets: [],
        tablesByWorkbookSheetIndex: [],
        tabs: [],
      },
    },
  });
  assert.deepEqual((await current).sheets, []);
  client.dispose();
});

test("XLSX Worker client cleans AbortSignal on success and response error", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({ createWorker: () => worker });
  const successSignal = new ControlledAbortSignal();
  const success = client.getRowsBatch(0, 0, 1, successSignal);
  worker.emit("message", {
    data: { id: worker.messages[0].id, success: true, result: ["row"] },
  });
  assert.deepEqual(await success, ["row"]);
  assert.equal(successSignal.addCount, 1);
  assert.equal(successSignal.removeCount, 1);
  assert.equal(successSignal.listenerCount, 0);

  const errorSignal = new ControlledAbortSignal();
  const failed = client.getRowsBatch(0, 1, 1, errorSignal);
  worker.emit("message", {
    data: { id: worker.messages[1].id, success: false, error: "bad response" },
  });
  await assert.rejects(failed, /bad response/);
  assert.equal(errorSignal.addCount, 1);
  assert.equal(errorSignal.removeCount, 1);
  assert.equal(errorSignal.listenerCount, 0);
  assert.equal(worker.terminated, true);
  client.dispose();
});

test("XLSX Worker client cleans AbortSignal when postMessage throws", async () => {
  const worker = new ControlledXlsxWorker({ respond: false, throwOnPost: true });
  const client = new core.XlsxWorkerClient({
    createWorker: () => worker,
    wasmSource: "https://assets.example/retry.wasm",
  });
  const signal = new ControlledAbortSignal();
  await assert.rejects(
    client.loadWorkbook(new ArrayBuffer(4), false, false, signal),
    /postMessage failed/,
  );
  assert.equal(signal.addCount, 1);
  assert.equal(signal.removeCount, 1);
  assert.equal(signal.listenerCount, 0);
  assert.equal(worker.messages.length, 0);
  assert.equal(worker.terminated, true);
  await assert.rejects(
    client.loadWorkbook(new ArrayBuffer(4)),
    /postMessage failed/,
  );
  client.dispose();
});

test("XLSX Worker disposal cancels every pending request and cleans once", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  let disposeCount = 0;
  const client = new core.XlsxWorkerClient({
    createWorker: () => worker,
    onDispose: () => { disposeCount += 1; },
  });
  const firstSignal = new ControlledAbortSignal();
  const secondSignal = new ControlledAbortSignal();
  const first = client.getRowsBatch(0, 0, 10, firstSignal);
  const second = client.getCellSnapshot(0, 0, 0, secondSignal);
  const firstRejection = assert.rejects(
    first,
    (error) => error?.name === "AbortError",
  );
  const secondRejection = assert.rejects(
    second,
    (error) => error?.name === "AbortError",
  );
  client.dispose();
  client.dispose();
  await Promise.all([firstRejection, secondRejection]);
  assert.equal(worker.terminated, true);
  assert.equal(worker.terminateCount, 1);
  assert.equal(disposeCount, 1);
  assert.equal(firstSignal.removeCount, 1);
  assert.equal(secondSignal.removeCount, 1);
  assert.equal(firstSignal.listenerCount, 0);
  assert.equal(secondSignal.listenerCount, 0);
  assert.equal(worker.listenerCount("message"), 0);
  assert.equal(worker.listenerCount("error"), 0);
  assert.equal(worker.listenerCount("messageerror"), 0);

  const messageCount = worker.messages.length;
  await assert.rejects(
    client.getRowsBatch(0, 0, 1),
    (error) => error?.name === "AbortError",
  );
  assert.equal(worker.messages.length, messageCount);
});

test("XLSX Worker error and messageerror permanently close the client", async (t) => {
  for (const faultType of ["error", "messageerror"]) {
    await t.test(faultType, async () => {
      const worker = new ControlledXlsxWorker({ respond: false });
      let disposeCount = 0;
      const client = new core.XlsxWorkerClient({
        createWorker: () => worker,
        onDispose: () => { disposeCount += 1; },
      });
      const firstSignal = new ControlledAbortSignal();
      const secondSignal = new ControlledAbortSignal();
      const first = client.getRowsBatch(0, 0, 1, firstSignal);
      const second = client.getCellSnapshot(0, 0, 0, secondSignal);
      const expectedMessage = faultType === "error"
        ? "worker exploded"
        : "Worker returned an unreadable response.";
      const firstRejection = assert.rejects(
        first,
        (error) => error?.name === "XlsxWorkerError" &&
          error?.message === expectedMessage,
      );
      const secondRejection = assert.rejects(
        second,
        (error) => error?.name === "XlsxWorkerError" &&
          error?.message === expectedMessage,
      );

      worker.emit(faultType, faultType === "error" ? { message: expectedMessage } : {});
      await Promise.all([firstRejection, secondRejection]);
      assert.equal(firstSignal.removeCount, 1);
      assert.equal(secondSignal.removeCount, 1);
      assert.equal(firstSignal.listenerCount, 0);
      assert.equal(secondSignal.listenerCount, 0);
      assert.equal(worker.terminated, true);
      assert.equal(worker.terminateCount, 1);
      assert.equal(disposeCount, 1);
      assert.equal(worker.listenerCount("message"), 0);
      assert.equal(worker.listenerCount("error"), 0);
      assert.equal(worker.listenerCount("messageerror"), 0);

      const messageCount = worker.messages.length;
      await assert.rejects(
        client.getRowsBatch(0, 0, 1),
        (error) => error?.name === "XlsxWorkerError" &&
          error?.message === expectedMessage,
      );
      assert.equal(worker.messages.length, messageCount);
      client.dispose();
      assert.equal(worker.terminateCount, 1);
      assert.equal(disposeCount, 1);
    });
  }
});

test("XLSX URL loading uses shared policy, controlled fetch and safe diagnostics URL", async () => {
  const bytes = bytesFromFile("sales-table.xlsx");
  const calls = [];
  const policy = {
    enabled: true,
    baseUrl: "https://app.example/viewer/",
    allowRelativeUrl: true,
    allowedProtocols: ["https:"],
    allowedOrigins: ["https://app.example"],
    fetch: async (url, init) => {
      calls.push({ url, init });
      return {
        ok: true,
        status: 200,
        url,
        headers: { get: () => null },
        arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
      };
    },
  };
  const result = await core.loadVerifiedXlsxSource("sales-table.xlsx?token=secret", policy);
  assert.equal(result.fileName, "sales-table.xlsx");
  assert.equal(result.resolvedUrl, "https://app.example/viewer/sales-table.xlsx");
  assert.equal(calls[0].init.redirect, "follow");
  assert.equal(calls[0].init.credentials, "omit");
  assert.equal(JSON.stringify(result).includes("secret"), false);

  const macroResult = await core.loadVerifiedXlsxSource("report.xlsm", policy);
  assert.equal(macroResult.fileName, "report.xlsm");
  assert.equal(macroResult.inputFormat, "workbook");

  const macroByMime = await core.loadVerifiedXlsxSource("download", {
    ...policy,
    fetch: async (url) => ({
      ok: true,
      status: 200,
      url,
      headers: {
        get: (name) => name.toLowerCase() === "content-type"
          ? "application/vnd.ms-excel.sheet.macroEnabled.12"
          : null,
      },
      arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
    }),
  });
  assert.equal(macroByMime.fileName, "download.xlsm");
});

test("spreadsheet URL loading accepts CSV by extension or response content type", async () => {
  const csv = new TextEncoder().encode("name,amount\nAlice,12\nBob,34\n");
  const csvBuffer = csv.buffer.slice(csv.byteOffset, csv.byteOffset + csv.byteLength);
  const policy = {
    enabled: true,
    baseUrl: "https://app.example/viewer/",
    allowRelativeUrl: true,
    allowedProtocols: ["https:"],
    allowedOrigins: ["https://app.example"],
    fetch: async (url) => ({
      ok: true,
      status: 200,
      url,
      headers: {
        get: (name) => name.toLowerCase() === "content-type" ? "text/csv; charset=utf-8" : null,
      },
      arrayBuffer: async () => csvBuffer,
    }),
  };

  const byExtension = await core.loadVerifiedXlsxSource("sales.csv", {
    ...policy,
    fetch: async (url) => ({
      ok: true,
      status: 200,
      url,
      headers: { get: () => null },
      arrayBuffer: async () => csvBuffer,
    }),
  });
  assert.equal(byExtension.fileName, "sales.csv");
  assert.equal(byExtension.inputFormat, "csv");

  const byContentType = await core.loadVerifiedXlsxSource("download", policy);
  assert.equal(byContentType.fileName, "download.csv");
  assert.equal(byContentType.inputFormat, "csv");
  assert.equal(byContentType.contentType, "text/csv; charset=utf-8");
});

test("XLSX URL loading rejects an oversized Content-Length before reading the body", async () => {
  let arrayBufferCalls = 0;
  let bodyCancelCalls = 0;
  const policy = {
    enabled: true,
    baseUrl: "https://app.example/",
    allowRelativeUrl: true,
    allowedProtocols: ["https:"],
    allowedOrigins: ["https://app.example"],
    fetch: async (url) => ({
      ok: true,
      status: 200,
      url,
      headers: { get: (name) => name.toLowerCase() === "content-length" ? "8" : null },
      body: { cancel: async () => { bodyCancelCalls += 1; } },
      arrayBuffer: async () => {
        arrayBufferCalls += 1;
        return new ArrayBuffer(8);
      },
    }),
  };

  await assert.rejects(
    core.loadVerifiedXlsxSource("book.xlsx", policy, undefined, { maxInputBytes: 4 }),
    (error) => error?.name === "XlsxSourceError" &&
      error?.code === "LIMIT_EXCEEDED" &&
      error?.phase === "input" &&
      error?.limit === "maxInputBytes" &&
      error?.actual === 8 &&
      error?.allowed === 4,
  );
  assert.equal(arrayBufferCalls, 0);
  assert.equal(bodyCancelCalls, 1);
});

test("XLSX URL loading cancels a streaming response as soon as maxInputBytes is exceeded", async () => {
  const chunks = [
    new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
    new Uint8Array([1, 2, 3, 4]),
    new Uint8Array([5, 6, 7, 8]),
  ];
  let reads = 0;
  let cancelCalls = 0;
  let releaseCalls = 0;
  let fallbackArrayBufferCalls = 0;
  const policy = {
    enabled: true,
    baseUrl: "https://app.example/",
    allowRelativeUrl: true,
    allowedProtocols: ["https:"],
    allowedOrigins: ["https://app.example"],
    fetch: async (url) => ({
      ok: true,
      status: 200,
      url,
      headers: { get: () => null },
      body: {
        getReader: () => ({
          read: async () => {
            const value = chunks[reads];
            reads += 1;
            return value ? { done: false, value } : { done: true, value: undefined };
          },
          cancel: async () => { cancelCalls += 1; },
          releaseLock: () => { releaseCalls += 1; },
        }),
      },
      arrayBuffer: async () => {
        fallbackArrayBufferCalls += 1;
        return new ArrayBuffer(0);
      },
    }),
  };

  await assert.rejects(
    core.loadVerifiedXlsxSource("book.xlsx", policy, undefined, { maxInputBytes: 5 }),
    (error) => error?.name === "XlsxSourceError" &&
      error?.code === "LIMIT_EXCEEDED" &&
      error?.phase === "input" &&
      error?.limit === "maxInputBytes" &&
      error?.actual === 8 &&
      error?.allowed === 5,
  );
  assert.equal(reads, 2);
  assert.equal(cancelCalls, 1);
  assert.equal(releaseCalls, 1);
  assert.equal(fallbackArrayBufferCalls, 0);
});

test("XLSX dangerous URL is rejected before fetch with the stable shared code", async () => {
  let requestCount = 0;
  const policy = {
    enabled: true,
    baseUrl: "https://app.example/",
    allowRelativeUrl: true,
    allowedProtocols: ["https:"],
    allowedOrigins: ["https://app.example"],
    fetch: async () => { requestCount += 1; throw new Error("must not fetch"); },
  };
  await assert.rejects(
    core.loadVerifiedXlsxSource("https://other.example/book.xlsx?token=secret", policy),
    (error) => error?.name === "XlsxSourceError" &&
      error?.code === "SOURCE_NOT_ALLOWED" &&
      !JSON.stringify(error).includes("secret"),
  );
  assert.equal(requestCount, 0);
});

test("XLSX runtimes isolate Worker and WASM configuration from legacy globals", async () => {
  assert.equal(typeof core.createXlsxRuntime, "function");
  const workersA = [];
  const workersB = [];
  const configA = {
    wasmSource: "https://assets.example/a.wasm",
    parseOptions: { showHiddenSheets: true, skipXmlParsing: true },
    limits: { maxArchiveEntries: 7, maxWorksheets: 3 },
    createWorker: () => {
      const worker = new ControlledXlsxWorker();
      workersA.push(worker);
      return worker;
    },
  };
  const runtimeA = core.createXlsxRuntime(configA);
  const runtimeB = core.createXlsxRuntime({
    wasmSource: "https://assets.example/b.wasm",
    createWorker: () => {
      const worker = new ControlledXlsxWorker();
      workersB.push(worker);
      return worker;
    },
  });
  configA.wasmSource = "https://mutated.invalid/a.wasm";
  configA.parseOptions.showHiddenSheets = false;
  configA.limits.maxArchiveEntries = 1;

  const clientA = runtimeA.createWorkerClient();
  const clientB = runtimeB.createWorkerClient();
  await Promise.all([
    clientA.loadWorkbook(new ArrayBuffer(4)),
    clientB.loadWorkbook(new ArrayBuffer(4)),
  ]);
  assert.notEqual(runtimeA.id, runtimeB.id);
  assert.equal(workersA[0].messages[0].payload.wasmSource, "https://assets.example/a.wasm");
  assert.equal(workersB[0].messages[0].payload.wasmSource, "https://assets.example/b.wasm");
  assert.deepEqual(runtimeA.parseOptions, { showHiddenSheets: true, skipXmlParsing: true });
  assert.equal(Object.isFrozen(runtimeA.limits), true);
  assert.equal(runtimeA.limits.maxArchiveEntries, 7);
  assert.equal(workersA[0].messages[0].payload.limits.maxWorksheets, 3);
  await clientA.parseCharts(new ArrayBuffer(4));
  assert.equal(workersA[0].messages[1].payload.wasmSource, undefined);
  assert.throws(
    () => core.setWasmSource("https://legacy.invalid/late.wasm"),
    /before the default main-thread WASM module initializes/,
  );

  runtimeA.dispose();
  runtimeB.dispose();
  assert.equal(workersA[0].terminated, true);
  assert.equal(workersB[0].terminated, true);
  let disposedError;
  assert.throws(
    () => runtimeA.createWorkerClient(),
    (error) => {
      disposedError = error;
      return error instanceof runtimeEntry.XlsxRuntimeError &&
        error.name === "XlsxRuntimeError" &&
        error.code === "RUNTIME_DISPOSED";
    },
  );
  assert.deepEqual(disposedError.toJSON(), {
    name: "XlsxRuntimeError",
    code: "RUNTIME_DISPOSED",
    message: "XLSX 运行实例已经销毁。",
    format: "xlsx",
    runtimeId: runtimeA.id,
  });
});

test("XLSX Worker preserves structured budget errors", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({ createWorker: () => worker });
  const pending = client.loadWorkbook(new ArrayBuffer(4));
  worker.emit("message", {
    data: {
      id: worker.messages[0].id,
      success: false,
      error: {
        code: "LIMIT_EXCEEDED",
        message: "shared strings exceeded",
        phase: "xml",
        limit: "maxSharedStrings",
        actual: 3,
        allowed: 2,
      },
    },
  });
  await assert.rejects(
    pending,
    (error) => error instanceof core.XlsxWorkerError &&
      error.code === "LIMIT_EXCEEDED" &&
      error.phase === "xml" &&
      error.limit === "maxSharedStrings" &&
      error.actual === 3 &&
      error.allowed === 2,
  );
  client.dispose();
});

test("XLSX Worker failures keep a stable public load error", () => {
  const error = core.toXlsxLoadError(
    new core.XlsxWorkerError("WORKER_FAILED", "worker initialization failed", {
      phase: "parse",
    }),
    "file",
  );
  assert.deepEqual(error, {
    code: "WORKER_UNAVAILABLE",
    message: "worker initialization failed",
    phase: "parse",
    sourceKind: "file",
  });
});

test("XLSX Worker timeout terminates the client for clean recovery", async () => {
  const worker = new ControlledXlsxWorker({ respond: false });
  const client = new core.XlsxWorkerClient({
    createWorker: () => worker,
    limits: { maxParseMs: 5 },
  });
  await assert.rejects(
    client.loadWorkbook(new ArrayBuffer(4)),
    (error) => error instanceof core.XlsxWorkerError &&
      error.code === "TIMEOUT" &&
      error.actual > error.allowed,
  );
  assert.equal(worker.terminated, true);
  client.dispose();
});

test("XLSX Worker reports an uncloneable result as WORKER_FAILED instead of timing out", async () => {
  const originalSelf = globalThis.self;
  const messages = [];
  const listeners = new Map();
  let throwOnce = true;
  globalThis.self = {
    addEventListener(type, listener) {
      listeners.set(type, listener);
    },
    postMessage(message) {
      if (throwOnce) {
        throwOnce = false;
        throw new Error("DataCloneError: could not be cloned");
      }
      messages.push(message);
    },
  };
  try {
    const workerUrl = new URL(
      "../../packages/xlsx-core/dist/xlsx-worker.js",
      import.meta.url,
    );
    workerUrl.searchParams.set("worker-response-test", String(Date.now()));
    await import(workerUrl.href);
    const onMessage = listeners.get("message");
    assert.equal(typeof onMessage, "function");
    onMessage({
      data: {
        id: 7,
        payload: { col: 0, row: 0, workbookSheetIndex: 0 },
        type: "getCellSnapshot",
      },
    });
    for (let attempt = 0; attempt < 50 && messages.length === 0; attempt += 1) {
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
    assert.equal(messages.length, 1);
    assert.equal(messages[0].id, 7);
    assert.equal(messages[0].success, false);
    assert.equal(messages[0].error.code, "WORKER_FAILED");
    assert.equal(messages[0].error.phase, "response");
    assert.match(messages[0].error.message, /无法返回结果/);
  } finally {
    if (originalSelf === undefined) delete globalThis.self;
    else globalThis.self = originalSelf;
  }
});

function fakeCalculationWorkbook({ formulas = [], sheetNames = ["Sheet1"], calculate }) {
  return {
    calculate,
    getSheet(index) {
      return {
        formulaCells: (formulas[index] ?? []).map((formula) => ({ formula })),
        free() {},
      };
    },
    sheetCount: sheetNames.length,
    sheetNames,
  };
}

test("XLSX safeCalculate skips unresolved sheet references before calculating", () => {
  let calculateCalls = 0;
  const workbook = fakeCalculationWorkbook({
    formulas: [["Missing!A1"]],
    calculate() {
      calculateCalls += 1;
      throw new Error("should not calculate");
    },
  });

  const result = core.safeCalculate(workbook);

  assert.equal(result.calculated, false);
  assert.equal(result.skipReason, "unresolved-sheet-refs");
  assert.equal(result.workbook, workbook);
  assert.equal(calculateCalls, 0);
});

test("XLSX safeCalculate reparses after a calculation trap", () => {
  const trapped = fakeCalculationWorkbook({
    formulas: [["SUM(A1:A2)"]],
    calculate() {
      throw new Error("wasm unreachable");
    },
  });
  const reparsed = fakeCalculationWorkbook({
    calculate() {},
  });
  let reparseCalls = 0;

  const result = core.safeCalculate(trapped, {
    reparse() {
      reparseCalls += 1;
      return reparsed;
    },
  });

  assert.equal(result.calculated, false);
  assert.equal(result.skipReason, "calculate-trapped");
  assert.equal(result.workbook, reparsed);
  assert.equal(reparseCalls, 1);
});

test("XLSX safeCalculate reports success without reparsing", () => {
  const workbook = fakeCalculationWorkbook({
    calculate() {},
  });
  let reparseCalls = 0;

  const result = core.safeCalculate(workbook, {
    reparse() {
      reparseCalls += 1;
      return workbook;
    },
  });

  assert.equal(result.calculated, true);
  assert.equal(result.skipReason, null);
  assert.equal(result.workbook, workbook);
  assert.equal(reparseCalls, 0);
});
