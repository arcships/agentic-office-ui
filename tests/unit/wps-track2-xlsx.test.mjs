import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { test } from "node:test";
import { pathToFileURL } from "node:url";
const requireFromXlsxCore = createRequire(new URL("../../packages/xlsx-core/package.json", import.meta.url));
const { unzipSync, zipSync, strFromU8, strToU8 } = requireFromXlsxCore("fflate");
import {
  XLSX_AGENT_TOOLS,
  getXlsxAgentToolDefinition,
  mergeWorkbookImageAssets,
  mergeWorkbookSheetAuthoringAssets,
  normalizeSpreadsheetToXlsxBytes,
  parseDispImgFormula,
  parseWorkbookImageAssets,
  setWorkbookCellImage,
} from "../../packages/xlsx-core/dist/index.js";
import {
  parseDispImgFormula as coreParseDispImgFormula,
} from "../../packages/xlsx-core/dist/core.js";

const repoRoot = new URL("../../", import.meta.url);
const corpusDir = new URL("tests/wps-ofd-corpus/files/", repoRoot);
const oracleDir = new URL("tests/wps-ofd-corpus/oracles/", repoRoot);

const readCorpus = (file) => new Uint8Array(readFileSync(new URL(file, corpusDir)));
const readOracle = (file) => JSON.parse(readFileSync(new URL(file, oracleDir), "utf8"));
const readRepoText = (relPath) => readFileSync(new URL(relPath, repoRoot), "utf8");

let cachedWasmModule = null;
async function getWasm() {
  if (cachedWasmModule) return cachedWasmModule;
  const wasmJsPath = new URL("packages/duke-sheets-wasm/dist/duke_sheets_wasm.js", repoRoot);
  const wasmBgPath = new URL("packages/duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm", repoRoot);
  const mod = await import(pathToFileURL(wasmJsPath.pathname.replace(/^\/([A-Za-z]:)/, "$1")).href);
  const wasmBytes = readFileSync(wasmBgPath);
  await mod.default({ module_or_path: wasmBytes });
  cachedWasmModule = mod;
  return mod;
}

function isZipMagic(bytes) {
  return bytes.byteLength >= 4
    && bytes[0] === 0x50
    && bytes[1] === 0x4b
    && bytes[2] === 0x03
    && bytes[3] === 0x04;
}

function readCellNumber(sheet, row, col) {
  const val = sheet.getCalculatedValueAt(row, col);
  try {
    if (val && typeof val.asNumber === "function" && val.is_number) {
      return val.asNumber();
    }
    const text = sheet.getFormattedValueAt(row, col);
    const cleaned = String(text ?? "").replace(/,/g, "").replace(/%$/, "").trim();
    const num = Number(cleaned);
    if (Number.isFinite(num)) {
      return String(text ?? "").trim().endsWith("%") ? num / 100 : num;
    }
    return NaN;
  } finally {
    if (val && typeof val.free === "function") val.free();
  }
}

function readCellText(sheet, row, col) {
  const val = sheet.getCalculatedValueAt(row, col);
  try {
    if (val && !val.is_empty && typeof val.toString === "function") {
      return val.toString();
    }
    return sheet.getFormattedValueAt(row, col) ?? "";
  } finally {
    if (val && typeof val.free === "function") val.free();
  }
}

function a1ToCoord(a1) {
  const match = /^([A-Za-z]+)(\d+)$/.exec(a1.trim());
  assert.ok(match, `Invalid A1 ref: ${a1}`);
  let col = 0;
  for (const ch of match[1].toUpperCase()) {
    col = col * 26 + (ch.charCodeAt(0) - 64);
  }
  return { row: Number(match[2]) - 1, col: col - 1 };
}

test("DISPIMG parser: core & index entry points match case-insensitive formulas", () => {
  assert.deepEqual(coreParseDispImgFormula('=DISPIMG("ID_PROD_001",1)'), { id: "ID_PROD_001", mode: 1 });
  assert.deepEqual(parseDispImgFormula('=dispimg("ID_PROD_002", 0)'), { id: "ID_PROD_002", mode: 0 });
  assert.deepEqual(parseDispImgFormula('=_xlfn.DISPIMG("ID_ABC")'), { id: "ID_ABC", mode: 1 });
  assert.equal(parseDispImgFormula("=SUM(A1:A3)"), null);
  assert.equal(parseDispImgFormula("plain text"), null);
});

test("Sample 1: wps-xlsx-dispimg-catalog.xlsx (G1-G4 closed loop)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("wps-xlsx-dispimg-catalog.xlsx");
  const oracle = readOracle("wps-xlsx-dispimg-catalog.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "wps-xlsx-dispimg-catalog.xlsx");
  assert.equal(norm.sourceFormat, "xlsx");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, false);

  // G1: Parse cellimages.xml + rels + floating image
  const assets = parseWorkbookImageAssets(norm.bytes);
  assert.ok(assets.cellImages, "cellImages must be parsed");
  for (const expected of oracle.cellImages) {
    const rec = assets.cellImages.byId[expected.id];
    assert.ok(rec, `Missing cell image ${expected.id}`);
    assert.equal(rec.mediaPath, expected.mediaPath);
    assert.ok(rec.bytes && rec.bytes.byteLength > 0);
  }
  assert.equal(assets.imagesByWorkbookSheetIndex[0]?.length, oracle.floatingImageCount);

  // G2: Load workbook, check formulas, DISPIMG modes, merged ranges, exact values
  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    const sheet = wb.getSheet(0);
    const merges = sheet.mergedRegions.map((m) => m.range);
    for (const r of oracle.mergedRanges) {
      assert.ok(merges.includes(r), `Missing merged range ${r}`);
    }
    for (const imgSpec of oracle.cellImages) {
      const { row, col } = a1ToCoord(imgSpec.formulaCells[0]);
      const parsed = parseDispImgFormula(sheet.getFormulaAt(row, col));
      assert.deepEqual(parsed, { id: imgSpec.id, mode: imgSpec.mode });
    }
    for (const [cell, expectedVal] of Object.entries(oracle.expectedFormulas)) {
      const { row, col } = a1ToCoord(cell);
      assert.equal(readCellNumber(sheet, row, col), expectedVal, `Mismatch at ${cell}`);
    }

    // G3/G4: Insert a new cell image via setWorkbookCellImage & export losslessly
    const tinyPng = Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
      "base64",
    );
    setWorkbookCellImage(assets, { id: "ID_AGENT_001", bytes: new Uint8Array(tinyPng), mimeType: "image/png", mode: 1 });
    sheet.setFormula("B6", '=DISPIMG("ID_AGENT_001",1)');

    const savedRaw = wb.saveXlsxBytes();
    const exported = mergeWorkbookImageAssets(savedRaw, assets, assets.sheetOrigins);
    assert.ok(isZipMagic(exported), "Export must start with PK\\x03\\x04");

    const zip = unzipSync(exported);
    assert.ok(zip["xl/cellimages.xml"], "xl/cellimages.xml must be preserved");
    assert.ok(zip["xl/_rels/cellimages.xml.rels"], "xl/_rels/cellimages.xml.rels must be preserved");
    assert.ok(zip["xl/media/image1.png"], "xl/media/image1.png must be preserved");
    assert.ok(zip["xl/media/image2.png"], "xl/media/image2.png must be preserved");
    assert.ok(zip["xl/media/image3.png"], "xl/media/image3.png must be preserved");
    const ct = strFromU8(zip["[Content_Types].xml"]);
    assert.match(ct, /PartName="\/xl\/cellimages\.xml"/);
    const wbRels = strFromU8(zip["xl/_rels/workbook.xml.rels"]);
    assert.match(wbRels, /http:\/\/www\.wps\.cn\/officeDocument\/2017\/cellImage/);

    // Isolated reload verification
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      const s2 = wb2.getSheet(0);
      for (const [cell, expectedVal] of Object.entries(oracle.expectedFormulas)) {
        const { row, col } = a1ToCoord(cell);
        assert.equal(readCellNumber(s2, row, col), expectedVal, `Reload mismatch at ${cell}`);
      }
      const reloadedAssets = parseWorkbookImageAssets(exported);
      assert.ok(reloadedAssets.cellImages?.byId.ID_PROD_001);
      assert.ok(reloadedAssets.cellImages?.byId.ID_AGENT_001);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 2: disguised-ooxml-as-et.et (magic-first XLSX + DISPIMG round-trip)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("disguised-ooxml-as-et.et");
  const oracle = readOracle("disguised-ooxml-as-et.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "disguised-ooxml-as-et.et");
  assert.equal(norm.sourceFormat, "xlsx");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, false);
  assert.equal(norm.isOle2Biff8, false);

  const assets = parseWorkbookImageAssets(norm.bytes);
  assert.ok(assets.cellImages);
  for (const expected of oracle.cellImages) {
    assert.ok(assets.cellImages.byId[expected.id], `Missing ${expected.id}`);
    assert.equal(assets.cellImages.byId[expected.id].mediaPath, expected.mediaPath);
  }

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    const sheet = wb.getSheet(0);
    for (const [cell, expectedVal] of Object.entries(oracle.expectedFormulas)) {
      const { row, col } = a1ToCoord(cell);
      assert.equal(readCellNumber(sheet, row, col), expectedVal);
    }
    const exported = mergeWorkbookImageAssets(wb.saveXlsxBytes(), assets, assets.sheetOrigins);
    assert.ok(isZipMagic(exported));
    const zip = unzipSync(exported);
    assert.ok(zip["xl/cellimages.xml"]);
    assert.ok(zip["xl/_rels/cellimages.xml.rels"]);
    for (const imgSpec of oracle.cellImages) {
      assert.ok(zip[imgSpec.mediaPath], `Missing exported ${imgSpec.mediaPath}`);
    }
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.equal(readCellNumber(wb2.getSheet(0), ...Object.values(a1ToCoord("E6"))), oracle.expectedFormulas.E6);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 3: legacy-wps-finance.et (OLE2 BIFF8 -> standard .xlsx)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("legacy-wps-finance.et");
  const oracle = readOracle("legacy-wps-finance.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "legacy-wps-finance.et");
  assert.equal(norm.sourceFormat, "et");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.equal(norm.isOle2Biff8, true);

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    let totalFormulas = 0;
    for (let i = 0; i < wb.sheetCount; i += 1) totalFormulas += wb.getSheet(i).formulaCount;
    assert.equal(totalFormulas, oracle.formulaCount);

    for (const sheetOracle of oracle.sheets) {
      const sheet = wb.getSheetByName(sheetOracle.name);
      assert.ok(sheet, `Missing sheet ${sheetOracle.name}`);
      const merges = sheet.mergedRegions.map((m) => m.range);
      for (const m of sheetOracle.mergedRanges) assert.ok(merges.includes(m));
      for (const [a1, spec] of Object.entries(sheetOracle.cells)) {
        const { row, col } = a1ToCoord(a1);
        if (spec.formula !== null) {
          assert.equal(sheet.getFormulaAt(row, col), spec.formula, `Formula mismatch ${sheetOracle.name}!${a1}`);
        }
        if (typeof spec.value === "number") {
          const actual = readCellNumber(sheet, row, col);
          assert.ok(Math.abs(actual - spec.value) < 1e-6, `Value mismatch ${sheetOracle.name}!${a1}: ${actual} vs ${spec.value}`);
        } else {
          assert.equal(readCellText(sheet, row, col), spec.value);
        }
      }
    }

    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.deepEqual(wb2.sheetNames, oracle.sheetNames);
      const s2 = wb2.getSheetByName("季度汇总");
      assert.ok(Math.abs(readCellNumber(s2, 1, 1) - 471500.75) < 1e-6);
      assert.ok(Math.abs(readCellNumber(s2, 2, 1) - 0.23459542) < 1e-5);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 4: legacy-wps-template.ett (OLE2 BIFF8 template -> standard .xlsx)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("legacy-wps-template.ett");
  const oracle = readOracle("legacy-wps-template.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "legacy-wps-template.ett");
  assert.equal(norm.sourceFormat, "ett");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.equal(norm.isOle2Biff8, true);

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    const sheet = wb.getSheet(0);
    assert.equal(sheet.formulaCount, oracle.formulaCount);
    for (const [a1, spec] of Object.entries(oracle.sheets[0].cells)) {
      const { row, col } = a1ToCoord(a1);
      assert.equal(sheet.getFormulaAt(row, col), spec.formula);
      assert.equal(readCellNumber(sheet, row, col), spec.value);
    }
    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.equal(readCellNumber(wb2.getSheet(0), 3, 3), 260000);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 5: disguised-ole2-as-xlsx.xlsx (OLE2 disguised as .xlsx)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("disguised-ole2-as-xlsx.xlsx");
  const oracle = readOracle("disguised-ole2-as-xlsx.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "disguised-ole2-as-xlsx.xlsx");
  assert.equal(norm.sourceFormat, "xls");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.equal(norm.isOle2Biff8, true);

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    assert.equal(readCellNumber(wb.getSheet(0), 1, 1), oracle.cells.B2);
    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.equal(readCellNumber(wb2.getSheet(0), 1, 1), oracle.cells.B2);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 6: disguised-html-table-as-xls.xls (HTML table + XSS/fetch blocking)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("disguised-html-table-as-xls.xls");
  const oracle = readOracle("disguised-html-table-as-xls.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "disguised-html-table-as-xls.xls");
  assert.equal(norm.sourceFormat, "html-xls");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.ok(isZipMagic(norm.bytes));

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    const sheet = wb.getSheet(0);
    assert.equal(readCellText(sheet, 0, 0), oracle.excelTitle);
    assert.equal(sheet.getFormulaAt(5, 2), oracle.excelFormulaC6);
    assert.equal(readCellNumber(sheet, 5, 2), oracle.excelC6);
    assert.ok(sheet.mergedRegions.some((m) => m.range === "A1:D1"));
    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.equal(readCellNumber(wb2.getSheet(0), 5, 2), oracle.excelC6);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }

  // XSS & external fetch sanitization check
  const dirtyHtml = `<html><body><script>alert(1)</script><iframe src="https://evil.example/x"></iframe><table><tr><td onclick="evil()" x:num="42"><img src="https://tracker.example/p.gif"/>Safe</td></tr></table></body></html>`;
  const cleanNorm = await normalizeSpreadsheetToXlsxBytes(strToU8(dirtyHtml), "dirty.xls");
  const cleanXml = strFromU8(unzipSync(cleanNorm.bytes)["xl/worksheets/sheet1.xml"]);
  assert.doesNotMatch(cleanXml, /alert|evil\.example|tracker\.example|onclick|iframe|script/i);
});

test("Sample 7: disguised-excel2003xml-as-xls.xls (SpreadsheetML + R1C1->A1)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("disguised-excel2003xml-as-xls.xls");
  const oracle = readOracle("disguised-excel2003xml-as-xls.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "disguised-excel2003xml-as-xls.xls");
  assert.equal(norm.sourceFormat, "excel-xml-2003");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.ok(isZipMagic(norm.bytes));

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    const sheet = wb.getSheet(0);
    const merges = sheet.mergedRegions.map((m) => m.range);
    for (const r of oracle.mergedRanges) assert.ok(merges.includes(r));
    assert.equal(sheet.getFormulaAt(4, 2), oracle.formulaC5);
    for (const [cell, expectedVal] of Object.entries(oracle.cells)) {
      const { row, col } = a1ToCoord(cell);
      assert.equal(readCellNumber(sheet, row, col), expectedVal, `Mismatch at ${cell}`);
    }
    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.equal(readCellNumber(wb2.getSheet(0), 4, 2), oracle.cells.C5);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 8: odf-spreadsheet-budget.ods (OpenFormula + sparse 1M row cap)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("odf-spreadsheet-budget.ods");
  const oracle = readOracle("odf-spreadsheet-budget.json");

  const started = Date.now();
  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "odf-spreadsheet-budget.ods");
  const elapsedMs = Date.now() - started;
  assert.ok(elapsedMs < 3000, `ODS parse took too long (${elapsedMs}ms) — sparse repeat cap failed?`);
  assert.equal(norm.sourceFormat, "ods");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.ok(isZipMagic(norm.bytes));

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    wb.calculate();
    assert.deepEqual(wb.sheetNames, oracle.sheetNames);
    const dept = wb.getSheetByName("部门预算");
    const overview = wb.getSheetByName("总览");
    assert.ok(dept && overview);
    assert.ok(dept.mergedRegions.some((m) => oracle.mergedRanges.includes(m.range)));
    assert.equal(readCellNumber(dept, 4, 1), oracle.cells.B5);
    assert.equal(readCellNumber(dept, 4, 2), oracle.cells.C5);
    assert.equal(readCellNumber(overview, 0, 1), oracle.cells.overviewB1);

    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      wb2.calculate();
      assert.equal(readCellNumber(wb2.getSheetByName("总览"), 0, 1), oracle.cells.overviewB1);
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 9: tabular-metrics-export.tsv (quoted tab + headers -> .xlsx)", async () => {
  const wasm = await getWasm();
  const raw = readCorpus("tabular-metrics-export.tsv");
  const oracle = readOracle("tabular-metrics-export.json");

  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "tabular-metrics-export.tsv");
  assert.equal(norm.sourceFormat, "tsv");
  assert.equal(norm.defaultExportFormat, "xlsx");
  assert.equal(norm.isConvertedFromLegacy, true);
  assert.ok(isZipMagic(norm.bytes));

  const wb = wasm.Workbook.fromBytes(norm.bytes);
  try {
    const sheet = wb.getSheet(0);
    const ur = sheet.usedRange();
    assert.equal(ur[2] - ur[0] + 1, oracle.rowCount);
    assert.equal(ur[3] - ur[1] + 1, oracle.columnCount);
    const headers = oracle.headers.map((_, col) => readCellText(sheet, 0, col));
    assert.deepEqual(headers, oracle.headers);
    assert.equal(readCellText(sheet, 1, 3), "包含 CJK 与\t制表符引用字段");
    const exported = wb.saveXlsxBytes();
    assert.ok(isZipMagic(exported));
    const wb2 = wasm.Workbook.fromBytes(exported);
    try {
      assert.equal(readCellText(wb2.getSheet(0), 1, 3), "包含 CJK 与\t制表符引用字段");
    } finally {
      wb2.free();
    }
  } finally {
    wb.free();
  }
});

test("Sample 10 (negative): negative-cfb-fat-loop.et throws CORRUPT_CFB within 50ms", async () => {
  const raw = readCorpus("negative-cfb-fat-loop.et");
  const oracle = readOracle("negative-cfb-fat-loop.json");
  const start = performance.now();
  await assert.rejects(
    () => normalizeSpreadsheetToXlsxBytes(raw, "negative-cfb-fat-loop.et"),
    (err) => err && err.code === oracle.expectedErrorCode,
  );
  const elapsed = performance.now() - start;
  assert.ok(elapsed < oracle.maxDetectionMs * 4, `Cycle detection should be fast (got ${elapsed.toFixed(1)}ms)`);
});

test("Bonus: rightToLeft sheet view flag is preserved by mergeWorkbookSheetAuthoringAssets", async () => {
  const raw = readCorpus("tabular-metrics-export.tsv");
  const norm = await normalizeSpreadsheetToXlsxBytes(raw, "rtl.tsv");
  const sourceZip = unzipSync(norm.bytes);
  const sheetXml = strFromU8(sourceZip["xl/worksheets/sheet1.xml"]);
  sourceZip["xl/worksheets/sheet1.xml"] = strToU8(
    sheetXml.replace("<sheetView tabSelected=\"1\"", "<sheetView tabSelected=\"1\" rightToLeft=\"1\""),
  );
  const savedZip = unzipSync(norm.bytes); // lacks rightToLeft
  const merged = mergeWorkbookSheetAuthoringAssets(zipSync(savedZip), sourceZip);
  const mergedSheetXml = strFromU8(unzipSync(merged)["xl/worksheets/sheet1.xml"]);
  assert.match(mergedSheetXml, /rightToLeft="1"/);
});

test("G3: set_cell_image Agent tool, session metadata, and XlsxGrid DISPIMG rendering invariants", () => {
  const tool = getXlsxAgentToolDefinition("set_cell_image");
  assert.ok(tool, "set_cell_image must be registered in XLSX_AGENT_TOOLS");
  assert.equal(tool.readOnly, false);
  assert.ok(XLSX_AGENT_TOOLS.some((t) => t.name === "set_cell_image"));
  assert.ok(tool.parameters.required.includes("cell"));
  assert.ok(tool.parameters.required.includes("dataUrl"));

  const sessionSrc = readRepoText("packages/vue-xlsx/src/composables/useXlsxAgentSession.ts");
  assert.match(sessionSrc, /getSourceFormat\(\)\s*\{\s*return controller\.sourceFormat;/);
  assert.match(sessionSrc, /getDefaultExportFormat\(\)\s*\{\s*return controller\.defaultExportFormat\s*\?\?\s*"xlsx";/);
  assert.match(sessionSrc, /isConvertedFromLegacy\(\)\s*\{\s*return controller\.isConvertedFromLegacy\s*\?\?\s*false;/);
  const coreSessionSrc = readRepoText("packages/xlsx-core/src/agent/session.ts");
  assert.match(coreSessionSrc, /case\s+"set_cell_image":/);
  assert.match(coreSessionSrc, /cellImageId:\s*dispImg\.id/);

  const gridSrc = readRepoText("packages/vue-xlsx/src/components/XlsxGrid.vue");
  assert.match(gridSrc, /function drawWpsCellImage\(/);
  assert.match(gridSrc, /ctx\.clip\(\);/);
  assert.match(gridSrc, /cellImage\.mode === 0/);
  assert.match(gridSrc, /state\.value = dispImg \? "" : value/);
});
