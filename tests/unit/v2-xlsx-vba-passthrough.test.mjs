import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const requireFromXlsxCore = createRequire(
  new URL("../../packages/xlsx-core/package.json", import.meta.url),
);
const { strToU8, unzipSync, zipSync, strFromU8 } = requireFromXlsxCore("fflate");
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
const { createXlsxAgentSession } = xlsxAgent;

const xlsxCore = await import(
  new URL("../../packages/xlsx-core/dist/index.js", import.meta.url).href
);
const { mergeWorkbookSheetAuthoringAssets, setWasmSource } = xlsxCore;

const wasmPath = new URL(
  "../../packages/xlsx-core/dist/assets/duke_sheets_wasm_bg.wasm",
  import.meta.url,
);
const wasmBytes = readFileSync(wasmPath);
setWasmSource(
  wasmBytes.buffer.slice(wasmBytes.byteOffset, wasmBytes.byteOffset + wasmBytes.byteLength),
);

const MACRO_CORPUS_PATH = new URL(
  "../editing-benchmark-corpus-v2/files/macro-xlsx-vba-and-pq.xlsm",
  import.meta.url,
);
const MACRO_CORPUS_BYTES = new Uint8Array(readFileSync(MACRO_CORPUS_PATH));

const SAMPLE_MACROS_PATH = new URL(
  "../../apps/demo/public/samples/xlsx-macros.xlsm",
  import.meta.url,
);
const SAMPLE_MACROS_BYTES = new Uint8Array(readFileSync(SAMPLE_MACROS_PATH));

const VERIFY_COM_SCRIPT_PATH = fileURLToPath(
  new URL("../../scripts/ci/verify-office-com-roundtrip.ps1", import.meta.url),
);

function sha256(bytes) {
  return createHash("sha256").update(bytes).digest("hex");
}

function unzipArchive(bytes) {
  const archive = unzipSync(new Uint8Array(bytes));
  const texts = {};
  for (const [k, v] of Object.entries(archive)) {
    if (k.endsWith(".xml") || k.endsWith(".rels") || k.endsWith(".vml")) {
      texts[k] = strFromU8(v);
    }
  }
  return { archive, texts };
}

function parseXmlDoc(xml) {
  return new XmlDomParser().parseFromString(xml, "application/xml");
}

function getElementsByLocalName(doc, localName) {
  return Array.from(doc.getElementsByTagName("*")).filter((el) => el.localName === localName);
}

function runExcelComRoundtrip(xlsmBytes, excelCells) {
  if (process.platform !== "win32") {
    return null;
  }
  const dir = mkdtempSync(join(tmpdir(), "v2-xlsm-com-"));
  const filePath = join(dir, "edited.xlsm");
  const manifestPath = join(dir, "manifest.json");
  const outJsonPath = join(dir, "result.json");
  writeFileSync(filePath, xlsmBytes);
  writeFileSync(
    manifestPath,
    JSON.stringify({
      items: [
        {
          id: "v2-xlsm-vba-passthrough",
          format: "xlsx",
          path: filePath,
          excelCells,
        },
      ],
    }),
    "utf8",
  );
  try {
    execFileSync(
      "powershell.exe",
      [
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        VERIFY_COM_SCRIPT_PATH,
        "-ManifestPath",
        manifestPath,
        "-OutJson",
        outJsonPath,
        "-TimeoutSeconds",
        "120",
      ],
      { encoding: "utf8", timeout: 135000 },
    );
    return JSON.parse(readFileSync(outJsonPath, "utf8"));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

test("v2 macro-xlsx-vba-and-pq.xlsm preserves vbaProject.bin, customXml, content types, rels, codeName, untouched sheets, and passes Excel COM", async () => {
  const { archive: srcArchive } = unzipArchive(MACRO_CORPUS_BYTES);
  const srcVbaHash = sha256(srcArchive["xl/vbaProject.bin"]);
  const srcSheet2Hash = sha256(srcArchive["xl/worksheets/sheet2.xml"]);
  const srcStylesHash = sha256(srcArchive["xl/styles.xml"]);
  const srcCustomItemHash = sha256(srcArchive["customXml/item1.xml"]);
  const srcCustomPropsHash = sha256(srcArchive["customXml/itemProps1.xml"]);
  const srcCustomRelsHash = sha256(srcArchive["customXml/_rels/item1.xml.rels"]);

  const session = await createXlsxAgentSession({
    bytes: MACRO_CORPUS_BYTES,
    fileName: "macro-xlsx-vba-and-pq.xlsm",
  });
  let exported;
  try {
    const txn = await session.applyAgentTransaction({
      calls: [
        {
          tool: "write_cells",
          args: { sheet: "Model", cells: [{ cell: "B2", value: 150 }] },
        },
      ],
    });
    assert.equal(txn.results[0].ok, true, txn.results[0].error);
    exported = await session.toBytes();
  } finally {
    await session.dispose();
  }

  const { archive: outArchive, texts } = unzipArchive(exported);

  // Byte-identical pass-through assertions
  assert.ok(outArchive["xl/vbaProject.bin"], "xl/vbaProject.bin must be present");
  assert.equal(
    sha256(outArchive["xl/vbaProject.bin"]),
    srcVbaHash,
    "xl/vbaProject.bin SHA-256 must be unchanged",
  );
  assert.equal(
    sha256(outArchive["xl/worksheets/sheet2.xml"]),
    srcSheet2Hash,
    "xl/worksheets/sheet2.xml SHA-256 must be unchanged",
  );
  assert.equal(
    sha256(outArchive["xl/styles.xml"]),
    srcStylesHash,
    "xl/styles.xml SHA-256 must be unchanged",
  );
  assert.ok(outArchive["customXml/item1.xml"], "customXml/item1.xml must be present");
  assert.equal(
    sha256(outArchive["customXml/item1.xml"]),
    srcCustomItemHash,
    "customXml/item1.xml SHA-256 must be unchanged",
  );
  assert.ok(outArchive["customXml/itemProps1.xml"], "customXml/itemProps1.xml must be present");
  assert.equal(
    sha256(outArchive["customXml/itemProps1.xml"]),
    srcCustomPropsHash,
    "customXml/itemProps1.xml SHA-256 must be unchanged",
  );
  assert.ok(
    outArchive["customXml/_rels/item1.xml.rels"],
    "customXml/_rels/item1.xml.rels must be present",
  );
  assert.equal(
    sha256(outArchive["customXml/_rels/item1.xml.rels"]),
    srcCustomRelsHash,
    "customXml/_rels/item1.xml.rels SHA-256 must be unchanged",
  );

  // [Content_Types].xml assertions
  const ctDoc = parseXmlDoc(texts["[Content_Types].xml"]);
  const overrides = getElementsByLocalName(ctDoc, "Override");
  const overrideMap = new Map(
    overrides.map((el) => [el.getAttribute("PartName"), el.getAttribute("ContentType")]),
  );
  assert.equal(
    overrideMap.get("/xl/workbook.xml"),
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "workbook main content type must remain macroEnabled",
  );
  assert.equal(
    overrideMap.get("/xl/vbaProject.bin"),
    "application/vnd.ms-office.vbaProject",
    "vbaProject.bin content type override must be preserved",
  );
  assert.equal(
    overrideMap.get("/customXml/itemProps1.xml"),
    "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
    "customXml itemProps content type override must be preserved",
  );
  for (const [partName] of overrideMap) {
    const entryPath = partName.replace(/^\//, "");
    assert.ok(outArchive[entryPath], `[Content_Types].xml Override points to missing entry: ${entryPath}`);
  }

  // xl/_rels/workbook.xml.rels assertions
  const relsDoc = parseXmlDoc(texts["xl/_rels/workbook.xml.rels"]);
  const rels = getElementsByLocalName(relsDoc, "Relationship");
  const relIds = rels.map((el) => el.getAttribute("Id"));
  assert.equal(
    new Set(relIds).size,
    relIds.length,
    `workbook.xml.rels contains duplicate r:id values: ${relIds.join(", ")}`,
  );
  const vbaRel = rels.find(
    (el) =>
      el.getAttribute("Type") ===
      "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
  );
  assert.ok(vbaRel, "workbook.xml.rels must keep the vbaProject relationship");
  assert.equal(vbaRel.getAttribute("Target"), "vbaProject.bin");
  const customXmlRel = rels.find(
    (el) =>
      el.getAttribute("Type") ===
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
  );
  assert.ok(customXmlRel, "workbook.xml.rels must keep the customXml relationship");
  assert.equal(customXmlRel.getAttribute("Target"), "../customXml/item1.xml");

  // xl/workbook.xml codeName assertion
  const wbDoc = parseXmlDoc(texts["xl/workbook.xml"]);
  const workbookPr = getElementsByLocalName(wbDoc, "workbookPr")[0];
  assert.equal(
    workbookPr?.getAttribute("codeName"),
    "ThisWorkbook",
    "workbookPr codeName must be preserved",
  );

  // Real MS Excel 16.0 COM round-trip check
  const comReport = runExcelComRoundtrip(exported, [
    { sheet: "Model", cell: "B2" },
    { sheet: "Model", cell: "B5" },
    { sheet: "Untouched", cell: "B1" },
  ]);
  if (comReport && comReport.officeAvailable) {
    assert.equal(comReport.timedOut, false, "Excel COM check must not time out");
    assert.equal(comReport.results.length, 1);
    const item = comReport.results[0];
    assert.equal(item.openOk, true, `Excel COM failed to open edited .xlsm: ${item.error}`);
    const cellMap = new Map(item.details.cells.map((c) => [`${c.sheet}!${c.cell}`, c]));
    assert.equal(cellMap.get("Model!B2")?.value, 150, "Excel COM Model!B2 must be 150");
    assert.equal(cellMap.get("Model!B2")?.isError, false);
    assert.equal(cellMap.get("Model!B5")?.value, 650, "Excel COM Model!B5 must recalculate to 650");
    assert.equal(cellMap.get("Model!B5")?.isError, false);
    assert.equal(cellMap.get("Untouched!B1")?.value, 999, "Excel COM Untouched!B1 must stay 999");
    assert.equal(cellMap.get("Untouched!B1")?.isError, false);
  }
});

test("mergeWorkbookSheetAuthoringAssets preserves vbaProjectSignature.bin, vbaData.xml, sheet codeName, and resolves rId collisions", () => {
  const { archive: srcArchive } = unzipArchive(MACRO_CORPUS_BYTES);
  const sigBytes = new Uint8Array([0x01, 0x02, 0x03, 0x04, 0xde, 0xad, 0xbe, 0xef]);
  const vbaDataBytes = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><vbaSuppData xmlns="http://schemas.microsoft.com/office/word/2006/wordml"/>',
  );
  const vbaRelsBytes = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature" Target="vbaProjectSignature.bin"/></Relationships>',
  );

  // Add signature, vbaData, vbaProject rels, and sheet codeName + sheetPr codeName to source archive
  srcArchive["xl/vbaProjectSignature.bin"] = sigBytes;
  srcArchive["xl/vbaData.xml"] = vbaDataBytes;
  srcArchive["xl/_rels/vbaProject.bin.rels"] = vbaRelsBytes;
  srcArchive["xl/workbook.xml"] = strToU8(
    strFromU8(srcArchive["xl/workbook.xml"]).replace(
      '<sheet name="Model" sheetId="1" r:id="rId1"/>',
      '<sheet name="Model" sheetId="1" codeName="Sheet1" r:id="rId1"/>',
    ),
  );
  srcArchive["xl/worksheets/sheet1.xml"] = strToU8(
    strFromU8(srcArchive["xl/worksheets/sheet1.xml"]).replace(
      "<sheetData>",
      '<sheetPr codeName="Sheet1"/><sheetData>',
    ),
  );
  // Force an rId collision by assigning vbaProject to rId1 in source rels
  srcArchive["xl/_rels/workbook.xml.rels"] = strToU8(
    strFromU8(srcArchive["xl/_rels/workbook.xml.rels"]).replace(
      'Id="rIdVbaProject"',
      'Id="rIdCollision"',
    ),
  );
  srcArchive["[Content_Types].xml"] = strToU8(
    strFromU8(srcArchive["[Content_Types].xml"]).replace(
      "</Types>",
      '<Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>' +
        '<Override PartName="/xl/vbaData.xml" ContentType="application/vnd.ms-excel.vbaData+xml"/></Types>',
    ),
  );

  // Build a stripped "saved" archive that dropped VBA, customXml, codeNames, and uses rIdCollision for styles
  const savedArchive = {
    "[Content_Types].xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        "</Types>",
    ),
    "_rels/.rels": srcArchive["_rels/.rels"],
    "xl/workbook.xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Model" sheetId="1" r:id="rId1"/><sheet name="Untouched" sheetId="2" r:id="rId2"/></sheets></workbook>',
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rIdCollision" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        "</Relationships>",
    ),
    "xl/worksheets/sheet1.xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>150</v></c></row></sheetData></worksheet>',
    ),
    "xl/worksheets/sheet2.xml": srcArchive["xl/worksheets/sheet2.xml"],
    "xl/styles.xml": srcArchive["xl/styles.xml"],
  };

  const mergedBytes = mergeWorkbookSheetAuthoringAssets(zipSync(savedArchive), srcArchive, {
    untouchedSheetIndexes: new Set([1]),
    preserveStyles: true,
  });
  const { archive: out, texts } = unzipArchive(mergedBytes);

  assert.equal(sha256(out["xl/vbaProject.bin"]), sha256(srcArchive["xl/vbaProject.bin"]));
  assert.equal(sha256(out["xl/vbaProjectSignature.bin"]), sha256(sigBytes));
  assert.equal(sha256(out["xl/vbaData.xml"]), sha256(vbaDataBytes));
  assert.equal(sha256(out["xl/_rels/vbaProject.bin.rels"]), sha256(vbaRelsBytes));
  assert.equal(sha256(out["customXml/item1.xml"]), sha256(srcArchive["customXml/item1.xml"]));

  const relsDoc = parseXmlDoc(texts["xl/_rels/workbook.xml.rels"]);
  const rels = getElementsByLocalName(relsDoc, "Relationship");
  const ids = rels.map((el) => el.getAttribute("Id"));
  assert.equal(new Set(ids).size, ids.length, "Colliding rId must be reassigned to a unique ID");
  const vbaRel = rels.find(
    (el) =>
      el.getAttribute("Type") ===
      "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
  );
  assert.ok(vbaRel);
  assert.notEqual(vbaRel.getAttribute("Id"), "rIdCollision");

  const wbDoc = parseXmlDoc(texts["xl/workbook.xml"]);
  assert.equal(getElementsByLocalName(wbDoc, "workbookPr")[0]?.getAttribute("codeName"), "ThisWorkbook");
  assert.equal(getElementsByLocalName(wbDoc, "sheet")[0]?.getAttribute("codeName"), "Sheet1");

  const s1Doc = parseXmlDoc(texts["xl/worksheets/sheet1.xml"]);
  assert.equal(getElementsByLocalName(s1Doc, "sheetPr")[0]?.getAttribute("codeName"), "Sheet1");

  const ctDoc = parseXmlDoc(texts["[Content_Types].xml"]);
  const ctMap = new Map(
    getElementsByLocalName(ctDoc, "Override").map((el) => [
      el.getAttribute("PartName"),
      el.getAttribute("ContentType"),
    ]),
  );
  assert.equal(
    ctMap.get("/xl/workbook.xml"),
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
  );
  assert.equal(
    ctMap.get("/xl/vbaProjectSignature.bin"),
    "application/vnd.ms-office.vbaProjectSignature",
  );
  assert.equal(ctMap.get("/xl/vbaData.xml"), "application/vnd.ms-excel.vbaData+xml");
});

test("sample xlsx-macros.xlsm round-trip preserves vbaProject.bin and macroEnabled content type", async () => {
  const { archive: srcArchive } = unzipArchive(SAMPLE_MACROS_BYTES);
  const srcVbaHash = sha256(srcArchive["xl/vbaProject.bin"]);
  const session = await createXlsxAgentSession({
    bytes: SAMPLE_MACROS_BYTES,
    fileName: "xlsx-macros.xlsm",
  });
  let exported;
  try {
    await session.applyAgentTransaction({
      calls: [{ tool: "write_cells", args: { sheet: "Macro Stub", cells: [{ cell: "A1", value: "Updated" }] } }],
    });
    exported = await session.toBytes();
  } finally {
    await session.dispose();
  }
  const { archive: outArchive, texts } = unzipArchive(exported);
  assert.equal(sha256(outArchive["xl/vbaProject.bin"]), srcVbaHash);
  assert.match(
    texts["[Content_Types].xml"],
    /application\/vnd\.ms-excel\.sheet\.macroEnabled\.main\+xml/,
  );
  assert.match(texts["[Content_Types].xml"], /application\/vnd\.ms-office\.vbaProject/);
  assert.match(
    texts["xl/_rels/workbook.xml.rels"],
    /http:\/\/schemas\.microsoft\.com\/office\/2006\/relationships\/vbaProject/,
  );
});

test("plain .xlsx without VBA/customXml is left untouched (no macro content type injected)", () => {
  const plainArchive = {
    "[Content_Types].xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        "</Types>",
    ),
    "_rels/.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    ),
    "xl/workbook.xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    ),
    "xl/worksheets/sheet1.xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>',
    ),
  };
  const savedBytes = zipSync(plainArchive);
  const merged = mergeWorkbookSheetAuthoringAssets(savedBytes, plainArchive);
  assert.equal(sha256(merged), sha256(savedBytes), "plain .xlsx bytes must be returned unchanged");
});
