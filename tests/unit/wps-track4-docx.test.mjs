// wps-track4-docx.test.mjs — Full Track 4 (DOCX Family) verification suite.
//
// Tests ALL 11 DOCX-family corpus samples against `tests/wps-ofd-corpus/manifest.json`
// and `tests/wps-ofd-corpus/oracles/*.json`:
//   G0 magic-first detection
//   G1 exact text / hex-brackets 〔2026〕 / tables / images / header & footer
//   G2 GB/T 9704 typography, 22x28 docGrid, VML <v:line>, <wpg:wgp>, comments
//   G3 useDocxAgentSession metadata + review/reject/accept/undo/redo
//   G4 export standard PK\x03\x04 .docx + isolated reload with edits persisted
// Plus MHTML XSS/offline security and WPS97/RTF/XML2003 edge checks.

import assert from "node:assert/strict";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { createRequire, register } from "node:module";
import { dirname, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath, pathToFileURL } from "node:url";

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..");
const corpusRoot = resolve(rootDir, "tests/wps-ofd-corpus/files");
const oracleRoot = resolve(rootDir, "tests/wps-ofd-corpus/oracles");
const manifest = JSON.parse(
  readFileSync(resolve(rootDir, "tests/wps-ofd-corpus/manifest.json"), "utf8"),
);

const docxRequire = createRequire(resolve(rootDir, "packages/docx-core/package.json"));
const { strFromU8, strToU8, unzipSync } = docxRequire("fflate");
const vueRequire = createRequire(resolve(rootDir, "packages/vue-docx/package.json"));
const vueUrl = pathToFileURL(vueRequire.resolve("vue")).href;
const docxCoreIndexUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/index.js"),
).href;
const docxCoreAgentUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/agent/index.js"),
).href;
const officeInteractionUrl = pathToFileURL(
  resolve(rootDir, "packages/office-interaction/src/index.ts"),
).href;
const officeRuntimeUrl = pathToFileURL(
  resolve(rootDir, "packages/office-runtime/dist/index.js"),
).href;
const useDocxAgentSessionUrl = pathToFileURL(
  resolve(rootDir, "packages/vue-docx/src/composables/useDocxAgentSession.ts"),
).href;

const resolveHookUrl = `data:text/javascript,${encodeURIComponent(`
  export async function resolve(specifier, context, nextResolve) {
    if (specifier === "vue") {
      return { url: ${JSON.stringify(vueUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/docx-core") {
      return { url: ${JSON.stringify(docxCoreIndexUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/docx-core/agent") {
      return { url: ${JSON.stringify(docxCoreAgentUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/office-interaction") {
      return { url: ${JSON.stringify(officeInteractionUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/office-runtime") {
      return { url: ${JSON.stringify(officeRuntimeUrl)}, shortCircuit: true };
    }
    if (
      specifier.startsWith(".") &&
      (context.parentURL?.includes("/office-interaction/src/") || context.parentURL?.includes("/vue-docx/src/")) &&
      !specifier.endsWith(".ts")
    ) {
      return nextResolve(specifier + ".ts", context);
    }
    return nextResolve(specifier, context);
  }
`)}`;
register(resolveHookUrl, import.meta.url);

const vue = await import(vueUrl);
const docxCore = await import(docxCoreIndexUrl);
const officeRuntime = await import(officeRuntimeUrl);
const { useDocxAgentSession } = await import(useDocxAgentSessionUrl);

await docxCore.initWasm(
  readFileSync(resolve(rootDir, "packages/docx-core/dist/assets/docx_wasm_bg.wasm")),
);

const TRACK4_SAMPLE_IDS = [
  "wps-docx-gov-official",
  "wps-docx-shapes-group",
  "disguised-ooxml-as-wps",
  "legacy-wps-notice",
  "legacy-wps-letterhead",
  "legacy-ms-word97",
  "office-rtf-contract",
  "disguised-rtf-as-doc",
  "disguised-mhtml-as-doc",
  "disguised-word2003xml-as-doc",
  "odf-text-editable",
];

function entryById(id) {
  const entry = manifest.entries.find((e) => e.id === id);
  assert.ok(entry, `manifest entry ${id} not found`);
  return entry;
}

function oracleFor(entry) {
  return JSON.parse(readFileSync(resolve(oracleRoot, entry.oracleFile), "utf8"));
}

function bufferFor(entry) {
  const buf = readFileSync(resolve(corpusRoot, entry.file));
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function collectParagraphs(nodes) {
  const out = [];
  for (const node of nodes ?? []) {
    if (node.type === "paragraph") {
      out.push(node);
    } else if (node.type === "table") {
      for (const row of node.rows ?? []) {
        for (const cell of row.cells ?? []) {
          out.push(...collectParagraphs(cell.nodes));
        }
      }
    }
  }
  return out;
}

function collectAllText(model) {
  const parts = [];
  const visit = (nodes) => {
    for (const node of nodes ?? []) {
      if (node.type === "paragraph") {
        for (const child of node.children ?? []) {
          if (child.type === "text") {
            parts.push(child.text);
          } else if (child.type === "image" || child.type === "drawing") {
            for (const p of child.textBox?.paragraphs ?? []) {
              parts.push(p.segments.map((s) => s.text).join(""));
            }
          }
        }
      } else if (node.type === "table") {
        for (const row of node.rows ?? []) {
          for (const cell of row.cells ?? []) {
            visit(cell.nodes);
          }
        }
      }
    }
  };
  visit(model.nodes);
  return parts.join("\n");
}

function collectTables(nodes) {
  return (nodes ?? []).filter((n) => n.type === "table");
}

function collectImages(nodes) {
  const imgs = [];
  for (const p of collectParagraphs(nodes)) {
    for (const c of p.children ?? []) {
      if (c.type === "image" && !c.syntheticTextBox) {
        imgs.push(c);
      }
    }
  }
  return imgs;
}

function countOccurrences(haystack, needle) {
  if (!needle) return 0;
  let count = 0;
  let pos = 0;
  while ((pos = haystack.indexOf(needle, pos)) !== -1) {
    count += 1;
    pos += needle.length;
  }
  return count;
}

function isPkZip(bytes) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  return u8.byteLength >= 4 && u8[0] === 0x50 && u8[1] === 0x4b && u8[2] === 0x03 && u8[3] === 0x04;
}

function createSessionHarness(model, pkg, meta) {
  const modelRef = vue.shallowRef(model);
  const past = [];
  const future = [];
  const controller = {
    fileName: meta.fileName,
    get model() {
      return modelRef.value;
    },
    get isDirty() {
      return past.length > 0;
    },
    get canUndo() {
      return past.length > 0;
    },
    get canRedo() {
      return future.length > 0;
    },
    undo() {
      if (past.length === 0) return;
      future.unshift(modelRef.value);
      modelRef.value = past.pop();
    },
    redo() {
      if (future.length === 0) return;
      past.push(modelRef.value);
      modelRef.value = future.shift();
    },
    async getDocxBytes() {
      return docxCore.serializeDocx(modelRef.value, pkg);
    },
  };
  const session = useDocxAgentSession(controller, {
    basePackage: pkg,
    fileName: meta.fileName,
    sourceFormat: meta.sourceFormat,
    defaultExportFormat: meta.defaultExportFormat,
    isConvertedFromLegacy: meta.isConvertedFromLegacy,
    defaultMode: "review",
    setModel(next) {
      modelRef.value = next;
    },
  });
  return { session, modelRef };
}

// ── GB/T 9704 typography & font size aliases ───────────────────────
test("GB/T 9704 font aliases and Chinese font size labels resolve cleanly", () => {
  for (const family of [
    "仿宋_GB2312",
    "楷体_GB2312",
    "方正小标宋简体",
    "华文中宋",
    "方正仿宋_GBK",
  ]) {
    assert.equal(
      docxCore.gdiHasFontMetrics(family),
      true,
      `expected GDI metrics alias for ${family}`,
    );
  }
  assert.equal(docxCore.resolveChineseFontSizePt("初号"), 42);
  assert.equal(docxCore.resolveChineseFontSizePt("二号"), 22);
  assert.equal(docxCore.resolveChineseFontSizePt("三号"), 16);
  assert.equal(docxCore.resolveChineseFontSizePt("小四"), 12);
  assert.equal(docxCore.resolveChineseFontSizePt("五号"), 10.5);
  assert.equal(docxCore.resolveChineseFontSizePt("八号"), 5);
});

// ── 22×28 docGrid (including Word 2003 hyphenated w:line-pitch) ────
test("parseSectionLayout supports GB/T 9704 22x28 docGrid and w:line-pitch", () => {
  const layout = docxCore.parseSectionLayout(
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="2098" w:right="1474" w:bottom="1984" w:left="1588"/>' +
      '<w:docGrid w:type="linesAndChars" w:linePitch="580" w:charSpace="4096"/></w:sectPr>',
  );
  assert.ok(layout.docGridLinePitchPx && layout.docGridLinePitchPx > 35);

  const word2003Layout = docxCore.parseSectionLayout(
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:docGrid w:type="lines" w:line-pitch="312"/></w:sectPr>',
  );
  assert.ok(word2003Layout.docGridLinePitchPx && word2003Layout.docGridLinePitchPx > 18);
});

// ── Dynamic import code-splitting (0 KB initial bundle increase) ───
test("non-OOXML parsers are code-split into separate lazy chunks", () => {
  const distFiles = readdirSync(resolve(rootDir, "packages/docx-core/dist"));
  const lazyChunks = distFiles.filter((f) =>
    /^(legacy-doc|rtf-document|mhtml-document|word-xml2003|starter-ooxml)-.*\.js$/.test(f),
  );
  assert.ok(
    lazyChunks.length >= 4,
    `expected lazy parser chunks in dist/, found: ${distFiles.join(", ")}`,
  );
});

// ── Full G0–G4 matrix across all 11 DOCX-family corpus samples ─────
for (const sampleId of TRACK4_SAMPLE_IDS) {
  test(`[G0-G4] ${sampleId}`, async () => {
    const entry = entryById(sampleId);
    const oracle = oracleFor(entry);
    const rawBuffer = bufferFor(entry);
    const rawBytes = new Uint8Array(rawBuffer);

    // G0: Magic-first detection
    const detected = officeRuntime.validateAndDetectSourceFormat({
      bytes: rawBytes,
      fileName: entry.file,
    });
    assert.ok(detected, `${sampleId}: detection returned undefined`);
    assert.equal(detected.family, entry.expectedDetection.family, `${sampleId}: family mismatch`);
    assert.equal(detected.format, entry.expectedDetection.format, `${sampleId}: format mismatch`);

    // Import via runtime path (useWorker: false)
    const imported = await docxCore.importDocxBuffer(rawBuffer, {
      useWorker: false,
      fileName: entry.file,
    });
    assert.ok(imported.model, `${sampleId}: missing model`);
    assert.ok(imported.package.parts.size >= 4, `${sampleId}: starter/OOXML package must have >=4 parts`);
    assert.equal(
      docxCore.isOpenDocumentModel(imported.model),
      false,
      `${sampleId}: must be editable (not locked view-only)`,
    );

    const allText = collectAllText(imported.model);
    const tables = collectTables(imported.model.nodes);
    const images = collectImages(imported.model.nodes);

    // G1: Text / brackets / tables / images / headers & footers
    for (const paraText of oracle.paragraphs ?? []) {
      if (paraText === "/" || /[\u0001\u0015]/.test(paraText)) continue;
      assert.ok(
        allText.includes(paraText),
        `${sampleId}: missing expected oracle text ${JSON.stringify(paraText)} in ${JSON.stringify(allText)}`,
      );
    }
    for (const txt of oracle.expectedText ?? []) {
      assert.ok(allText.includes(txt), `${sampleId}: missing expectedText ${JSON.stringify(txt)}`);
    }

    // Specific sample assertions (G1 & G2)
    if (sampleId === "wps-docx-gov-official") {
      assert.equal(
        countOccurrences(allText, "星办发〔2026〕18号"),
        1,
        "mc:AlternateContent must not duplicate 发文字号 text",
      );
      assert.ok(allText.includes("〔2026〕"), "hexagonal brackets 〔2026〕 must survive");
      const vmlLine = imported.model.nodes
        .flatMap((n) => (n.type === "paragraph" ? n.children : []))
        .find((c) => c.type === "drawing" && /<v:line\b/i.test(c.sourceXml ?? ""));
      assert.ok(vmlLine, "VML <v:line> divider must be preserved");
      assert.equal(vmlLine.shape?.strokeColor, "#CC0000");
      assert.ok((vmlLine.shape?.strokeWidthPx ?? 0) >= 2);
      assert.equal(vmlLine.name, "redline1");
      assert.ok(
        imported.package.parts.get("word/document.xml")?.content.includes("方正小标宋简体"),
        "expected 方正小标宋简体 font preserved",
      );
      assert.ok(
        imported.package.parts.get("word/document.xml")?.content.includes("仿宋_GB2312"),
        "expected 仿宋_GB2312 font preserved",
      );
    }

    if (sampleId === "wps-docx-shapes-group") {
      assert.equal(
        countOccurrences(allText, "步骤一：魔数识别"),
        1,
        "grouped shape step 1 must appear exactly once",
      );
      assert.equal(
        countOccurrences(allText, "步骤二：标准输出"),
        1,
        "grouped shape step 2 must NOT be lost",
      );
      assert.equal(
        imported.model.metadata.comments?.length ?? 0,
        oracle.commentCount,
        "comment count mismatch",
      );
    }

    if (sampleId === "legacy-wps-letterhead") {
      const hdrText = (imported.model.metadata.headerSections ?? [])
        .map((h) => collectParagraphs(h.nodes).map((p) => p.children.map((c) => c.text ?? "").join("")).join(""))
        .join("\n");
      const ftrText = (imported.model.metadata.footerSections ?? [])
        .map((f) => collectParagraphs(f.nodes).map((p) => p.children.map((c) => c.text ?? "").join("")).join(""))
        .join("\n");
      assert.ok(hdrText.includes(oracle.headerText), `missing header text, got ${JSON.stringify(hdrText)}`);
      assert.ok(ftrText.includes(oracle.footerText), `missing footer text, got ${JSON.stringify(ftrText)}`);
    }

    if (oracle.tableCount !== undefined) {
      assert.equal(tables.length, oracle.tableCount, `${sampleId}: tableCount mismatch`);
    }
    if (Array.isArray(oracle.tables)) {
      assert.ok(
        tables.length >= oracle.tables.length,
        `${sampleId}: expected >= ${oracle.tables.length} tables, got ${tables.length}`,
      );
      oracle.tables.forEach((expTbl, tIdx) => {
        const tbl = tables[tIdx];
        assert.equal(tbl.rows.length, expTbl.rows, `${sampleId}: table[${tIdx}] row count mismatch`);
        assert.equal(tbl.rows[0]?.cells.length, expTbl.cols, `${sampleId}: table[${tIdx}] col count mismatch`);
        if (Array.isArray(expTbl.cells)) {
          expTbl.cells.forEach((expRow, rIdx) => {
            expRow.forEach((expCell, cIdx) => {
              const actual = collectParagraphs(tbl.rows[rIdx]?.cells[cIdx]?.nodes)
                .map((p) => p.children.map((c) => (c.type === "text" ? c.text : "")).join(""))
                .join("")
                .trim();
              assert.equal(actual, expCell, `${sampleId}: cell[${rIdx},${cIdx}] mismatch`);
            });
          });
        }
      });
    }

    if (typeof oracle.imageCount === "number" && oracle.imageCount > 0) {
      assert.ok(
        images.length >= oracle.imageCount,
        `${sampleId}: expected >= ${oracle.imageCount} images, got ${images.length}`,
      );
      for (const img of images) {
        assert.ok(img.data instanceof Uint8Array && img.data.byteLength > 16, `${sampleId}: empty image bytes`);
        assert.match(img.src ?? "", /^data:image\/(png|jpeg);base64,/);
      }
    }

    // G3: useDocxAgentSession metadata + review/reject/undo/redo
    const expectedConverted = ![
      "wps-docx-gov-official",
      "wps-docx-shapes-group",
      "disguised-ooxml-as-wps",
    ].includes(sampleId);
    const { session } = createSessionHarness(imported.model, imported.package, {
      fileName: entry.file,
      sourceFormat: imported.sourceFormat ?? detected.format,
      defaultExportFormat: "docx",
      isConvertedFromLegacy: imported.isConvertedFromLegacy ?? expectedConverted,
    });
    assert.equal(session.format, "docx");
    assert.equal(session.defaultExportFormat, "docx");
    assert.equal(session.sourceFormat, imported.sourceFormat ?? detected.format);
    assert.equal(session.isConvertedFromLegacy, expectedConverted);
    assert.equal(session.state.value.defaultExportFormat, "docx");
    assert.equal(session.state.value.isConvertedFromLegacy, expectedConverted);

    const marker = `[T4-EDIT-${sampleId}]`;
    const beforeLen = session.model.value.nodes.length;
    const txnReject = await session.applyAgentTransaction({
      calls: [{ tool: "insert_paragraph", args: { afterNodeIndex: 0, text: marker } }],
    });
    assert.equal(txnReject.applied, true, `${sampleId}: review insert failed`);
    assert.equal(txnReject.proposals.length, 1);
    assert.equal(session.model.value.nodes.length, beforeLen + 1);
    assert.equal(session.rejectProposal(txnReject.proposals[0].id), true);
    assert.equal(session.model.value.nodes.length, beforeLen, `${sampleId}: reject must revert inserted paragraph`);

    const txnAccept = await session.applyAgentTransaction({
      calls: [{ tool: "insert_paragraph", args: { afterNodeIndex: 0, text: marker } }],
    });
    assert.equal(txnAccept.applied, true);
    assert.equal(session.acceptProposal(txnAccept.proposals[0].id), true);
    assert.equal(session.undo(), true);
    assert.equal(session.redo(), true);
    assert.ok(collectAllText(session.model.value).includes(marker), `${sampleId}: redo must restore edit`);

    // G4: Export standard PK\x03\x04 .docx & reload in isolated runtime
    const exportedBytes = await session.toBytes();
    assert.equal(isPkZip(exportedBytes), true, `${sampleId}: exported file must be PK\\x03\\x04 .docx`);
    const zipEntries = unzipSync(exportedBytes);
    assert.ok(zipEntries["[Content_Types].xml"], `${sampleId}: missing [Content_Types].xml`);
    assert.ok(zipEntries["word/document.xml"], `${sampleId}: missing word/document.xml`);
    assert.ok(zipEntries["word/_rels/document.xml.rels"], `${sampleId}: missing document.xml.rels`);

    const exportedDocXml = strFromU8(zipEntries["word/document.xml"]);
    assert.ok(exportedDocXml.includes(marker), `${sampleId}: exported document.xml missing edit marker`);

    const reloaded = await docxCore.buildDocModelFromBytes(exportedBytes);
    const reloadedText = collectAllText(reloaded.model);
    assert.ok(reloadedText.includes(marker), `${sampleId}: reloaded model missing persisted edit`);
    for (const paraText of oracle.paragraphs ?? []) {
      if (paraText === "/" || /[\u0001\u0015]/.test(paraText)) continue;
      assert.ok(reloadedText.includes(paraText), `${sampleId}: reloaded model lost ${JSON.stringify(paraText)}`);
    }
  });
}

// ── Security: MHTML strips active content and blocks external URLs ─
test("MHTML parser strips <script>/<iframe>/on*/javascript: and ignores external http(s) images", async () => {
  const maliciousMhtml = strToU8(
    [
      "MIME-Version: 1.0",
      'Content-Type: multipart/related; boundary="BND"',
      "",
      "--BND",
      "Content-Type: text/html; charset=utf-8",
      "Content-Transfer-Encoding: 8bit",
      "",
      "<html><body>",
      '<h1>安全文档标题</h1>',
      '<script>window.__pwned = true; fetch("https://evil.invalid/x");</script>',
      '<iframe src="https://evil.invalid/frame"></iframe>',
      '<p onclick="evil()">正文内容保留</p>',
      '<img src="https://evil.invalid/tracker.png" onerror="evil()" />',
      '<a href="javascript:alert(1)">危险链接文本</a>',
      "</body></html>",
      "--BND--",
      "",
    ].join("\r\n"),
  );

  const prevFetch = globalThis.fetch;
  let fetchCalled = false;
  globalThis.fetch = async () => {
    fetchCalled = true;
    throw new Error("must not fetch external URLs");
  };
  try {
    const res = await docxCore.importDocxBuffer(
      maliciousMhtml.buffer.slice(maliciousMhtml.byteOffset, maliciousMhtml.byteOffset + maliciousMhtml.byteLength),
      { useWorker: false, fileName: "evil.doc" },
    );
    assert.equal(fetchCalled, false, "MHTML parser must NEVER call fetch()");
    const text = collectAllText(res.model);
    assert.ok(text.includes("安全文档标题"));
    assert.ok(text.includes("正文内容保留"));
    assert.ok(!text.includes("__pwned"));
    assert.ok(!text.includes("evil.invalid"));
    assert.equal(collectImages(res.model.nodes).length, 0, "external http(s) image must not be loaded");
    const linkRun = collectParagraphs(res.model.nodes)
      .flatMap((p) => p.children)
      .find((c) => c.type === "text" && c.text.includes("危险链接文本"));
    assert.equal(linkRun?.link, undefined, "javascript: href must be stripped");
  } finally {
    globalThis.fetch = prevFetch;
  }
});
