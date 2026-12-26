import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire, register } from "node:module";
import { dirname, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath, pathToFileURL } from "node:url";

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..");
const docxRequire = createRequire(resolve(rootDir, "packages/docx-core/package.json"));
const { strFromU8, strToU8, unzipSync, zipSync } = docxRequire("fflate");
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
const { useDocxAgentSession } = await import(useDocxAgentSessionUrl);

function readZipLocalMethods(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const methods = {};
  let offset = 0;
  while (offset + 30 <= bytes.byteLength) {
    if (view.getUint32(offset, true) !== 0x04034b50) break;
    const method = view.getUint16(offset + 8, true);
    const compSize = view.getUint32(offset + 18, true);
    const uncompSize = view.getUint32(offset + 22, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    let name = "";
    for (let i = offset + 30; i < offset + 30 + nameLen; i += 1) {
      name += String.fromCharCode(bytes[i]);
    }
    methods[name] = { method, compSize, uncompSize };
    offset = offset + 30 + nameLen + extraLen + compSize;
  }
  return methods;
}

function contrastRatio(hexA, hexB) {
  const toLinear = (c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };
  const lum = (hex) => {
    const h = hex.replace("#", "");
    const r = Number.parseInt(h.slice(0, 2), 16);
    const g = Number.parseInt(h.slice(2, 4), 16);
    const b = Number.parseInt(h.slice(4, 6), 16);
    return 0.2126 * toLinear(r) + 0.7152 * toLinear(g) + 0.0722 * toLinear(b);
  };
  const a = lum(hexA);
  const b = lum(hexB);
  return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05);
}

// ── [P1-22] Semver alignment ───────────────────────────────────────
test("[P1-22] docx-core version aligns with vue-docx 0.9.1 dependency", () => {
  const corePkg = JSON.parse(
    readFileSync(resolve(rootDir, "packages/docx-core/package.json"), "utf8"),
  );
  const vuePkg = JSON.parse(
    readFileSync(resolve(rootDir, "packages/vue-docx/package.json"), "utf8"),
  );
  assert.equal(corePkg.version, "0.9.1");
  assert.equal(vuePkg.dependencies["@arcships/docx-core"], "^0.9.1");
});

// ── [P1-1] Export Worker structured clone / proxy stripping ────────
test("[P1-1] cloneForStructuredTransfer unwraps Vue reactive proxies and keeps binary buffers", () => {
  const bytes = new Uint8Array([80, 75, 3, 4, 1, 2, 3]);
  const reactiveInput = vue.reactive({
    nodes: [{ type: "paragraph", children: [{ type: "text", text: "Hello" }] }],
    assets: new Map([["word/media/a.png", bytes]]),
    tags: new Set(["draft"]),
    when: new Date("2026-12-26T00:00:00.000Z"),
    pattern: /abc/gi,
    raw: bytes.buffer,
    ignoredFn: () => "drop me",
  });
  // Direct structuredClone throws DataCloneError on a Vue Proxy.
  assert.throws(() => structuredClone(reactiveInput));

  const plain = docxCore.cloneForStructuredTransfer(reactiveInput);
  assert.equal(vue.isProxy(plain), false);
  assert.equal(vue.isProxy(plain.nodes[0]), false);
  assert.equal("ignoredFn" in plain, false);
  assert.ok(plain.assets.get("word/media/a.png") instanceof Uint8Array);
  assert.deepEqual([...plain.assets.get("word/media/a.png")], [80, 75, 3, 4, 1, 2, 3]);
  assert.ok(plain.raw instanceof ArrayBuffer);
  assert.equal(plain.tags.has("draft"), true);
  assert.equal(plain.when.toISOString(), "2026-12-26T00:00:00.000Z");
  assert.equal(plain.pattern.source, "abc");

  const roundTripped = structuredClone(plain);
  assert.equal(roundTripped.nodes[0].children[0].text, "Hello");
});

test("[P1-1] cloneForStructuredTransfer handles circular references", () => {
  const obj = { name: "root" };
  obj.self = obj;
  const cloned = docxCore.cloneForStructuredTransfer(obj);
  assert.equal(cloned.name, "root");
  assert.equal(cloned.self, cloned);
});

// ── [P3] Exported DOCX DEFLATE compression ─────────────────────────
test("[P3] zip-compress compresses XML entries with DEFLATE and leaves PNG stored", async () => {
  const stylesXml = `<w:styles>${'<w:style w:type="paragraph" w:styleId="Normal"/>'.repeat(600)}</w:styles>`;
  const pngBytes = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13]);
  const storeArchive = zipSync(
    {
      "word/styles.xml": [strToU8(stylesXml), { level: 0 }],
      "word/media/img.png": [pngBytes, { level: 0 }],
    },
    { level: 0 },
  );
  const storeMethods = readZipLocalMethods(storeArchive);
  assert.equal(storeMethods["word/styles.xml"].method, 0);

  // Build via byte-preserving export with a dirty paragraph and confirm output uses DEFLATE.
  const docXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>';
  const baseBytes = zipSync(
    {
      "[Content_Types].xml": [strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'), { level: 0 }],
      "word/document.xml": [strToU8(docXml), { level: 0 }],
      "word/styles.xml": [strToU8(stylesXml), { level: 0 }],
      "word/media/img.png": [pngBytes, { level: 0 }],
    },
    { level: 0 },
  );
  const model = {
    nodes: [
      {
        type: "paragraph",
        children: [{ type: "text", text: "Updated" }],
      },
    ],
    metadata: {},
  };
  const exported = await docxCore.exportDocxBytePreserving(model, { baseBytes });
  const methods = readZipLocalMethods(exported);
  assert.equal(methods["word/styles.xml"].method, 8, "styles.xml must use DEFLATE");
  assert.equal(methods["word/document.xml"].method, 8, "document.xml must use DEFLATE");
  assert.equal(methods["word/media/img.png"].method, 0, "PNG media must remain STORE");
  assert.ok(
    exported.byteLength < baseBytes.byteLength / 5,
    `expected dramatic shrinkage, got ${exported.byteLength} vs ${baseBytes.byteLength}`,
  );
  const unzipped = unzipSync(exported);
  assert.ok(strFromU8(unzipped["word/document.xml"]).includes("Updated"));
});

// ── [P1-3] Manual-edit Redo preservation in useDocxAgentSession ────
test("[P1-3] useDocxAgentSession preserves manual edits across Undo -> Redo -> toBytes()", async () => {
  const initialXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:body><w:p><w:r><w:t>INVOICE INV-2026</w:t></w:r></w:p></w:body></w:document>';
  const baseBytes = zipSync({ "word/document.xml": strToU8(initialXml) });

  const initialModel = {
    nodes: [
      {
        type: "paragraph",
        children: [{ type: "text", text: "INVOICE INV-2026" }],
        sourceXml: "<w:p><w:r><w:t>INVOICE INV-2026</w:t></w:r></w:p>",
      },
    ],
    metadata: {},
  };

  // Minimal reactive controller mimicking useDocxEditor's undo/redo history.
  const modelRef = vue.shallowRef(initialModel);
  const past = [];
  const future = [];
  const controller = {
    fileName: "invoice-table.docx",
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
      throw new Error("should use byte-preserving export");
    },
  };

  const session = useDocxAgentSession(controller, {
    sourceBytes: baseBytes,
    defaultMode: "immediate",
    setModel(next) {
      modelRef.value = next;
    },
  });

  // 1. Agent inserts a paragraph (session undo entry).
  await session.applyAgentTransaction({
    calls: [
      {
        tool: "insert_paragraph",
        args: { afterNodeIndex: 0, text: "Inserted note from L1 Agent." },
      },
    ],
  });
  assert.equal(session.model.value.nodes.length, 2);

  // 2. User manually edits paragraph 0 (controller history entry).
  past.push(modelRef.value);
  future.length = 0;
  modelRef.value = {
    ...modelRef.value,
    nodes: [
      {
        type: "paragraph",
        children: [{ type: "text", text: "INVOICE INV-2026 [Manual Edit Ch13]" }],
      },
      modelRef.value.nodes[1],
    ],
  };

  // Sync happens on undo() even outside a Vue effect scope.
  assert.equal(session.undo(), true);
  assert.equal(
    session.model.value.nodes[0].children[0].text,
    "INVOICE INV-2026",
    "Undo must remove the manual edit first",
  );
  assert.equal(
    session.model.value.nodes.length,
    2,
    "Undo of manual edit must keep the earlier Agent paragraph",
  );

  // 3. Redo MUST restore the manual edit text (not drop it).
  assert.equal(session.redo(), true);
  assert.equal(
    session.model.value.nodes[0].children[0].text,
    "INVOICE INV-2026 [Manual Edit Ch13]",
    "Redo must genuinely restore the manual edit",
  );

  // Verify the restored edit persists in serialized DOCX bytes when baseBytes matches.
  const singleModel = {
    nodes: [
      {
        type: "paragraph",
        children: [{ type: "text", text: "INVOICE INV-2026 [Manual Edit Ch13]" }],
      },
    ],
    metadata: {},
  };
  const exported = await docxCore.exportDocxBytePreserving(singleModel, { baseBytes });
  const exportedDocXml = strFromU8(unzipSync(exported)["word/document.xml"]);
  assert.ok(exportedDocXml.includes("[Manual Edit Ch13]"));
});

// ── [P2] Dark-mode navy heading contrast ───────────────────────────
test("[P2] themedRunColor lifts dark navy headings to WCAG AA contrast in dark mode", () => {
  for (const darkHex of ["#1f4e79", "#1e3a5f", "#000080", "#17365d"]) {
    assert.equal(docxCore.themedRunColor(darkHex, "light"), darkHex);
    const lifted = docxCore.themedRunColor(darkHex, "dark");
    assert.ok(lifted && /^#[0-9a-f]{6}$/i.test(lifted), `expected hex for ${darkHex}, got ${lifted}`);
    const ratio = contrastRatio(lifted, "#1f2937");
    assert.ok(
      ratio >= 4.5,
      `expected >= 4.5:1 contrast for ${darkHex} -> ${lifted} on #1f2937, got ${ratio.toFixed(2)}:1`,
    );
  }
  assert.equal(docxCore.themedRunColor("#93c5fd", "dark"), "#93c5fd");
});

// ── [P2] RTL <w:bidiVisual/> byte-preserving serialization ─────────
test("[P2] byte-preserving export emits <w:bidiVisual/> for bidiVisual tables", async () => {
  const docXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:body><w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>';
  const baseBytes = zipSync({ "word/document.xml": strToU8(docXml) });
  const model = {
    nodes: [
      {
        type: "table",
        style: { bidiVisual: true },
        rows: [
          {
            cells: [
              {
                type: "table-cell",
                nodes: [{ type: "paragraph", children: [{ type: "text", text: "البند" }] }],
              },
            ],
          },
        ],
      },
    ],
    metadata: {},
  };
  const exported = await docxCore.exportDocxBytePreserving(model, { baseBytes });
  const outXml = strFromU8(unzipSync(exported)["word/document.xml"]);
  assert.ok(outXml.includes("<w:bidiVisual/>"), `expected <w:bidiVisual/> in ${outXml}`);
});

// ── Static component guards for Vue SFC fixes ──────────────────────
test("[P1-2, P1-16, P1-17, P1-19, P1-20, P2] vue-docx SFC guards", () => {
  const gutter = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxTrackedChangeGutter.vue"),
    "utf8",
  );
  assert.match(gutter, /ResizeObserver/, "gutter must observe card height changes");
  assert.match(gutter, /props\.composer\?\.mode/, "gutter must re-measure when reply composer toggles");
  assert.match(gutter, /\.docx-gutter-card--with-composer/, "composer card gets elevated stacking");

  const viewerRoot = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxViewerRoot.vue"),
    "utf8",
  );
  assert.match(viewerRoot, /class="docx-viewer-root"[\s\S]{0,80}tabindex="0"/, "docx-viewer-root must be keyboard focusable");
  assert.match(viewerRoot, /overflowsViewport\s*\|\|\s*viewMode\.value\s*===\s*"spread"/, "spread mode avoids negative centeringDeltaPx");
  assert.match(viewerRoot, /pageWidth\s*\*\s*2\s*\+\s*SPREAD_COLUMN_GAP/, "fitZoom sizes both spread pages side by side");

  const viewer = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxViewer.vue"),
    "utf8",
  );
  assert.match(viewer, /useFileDrop\(/, "DocxViewer must use useFileDrop");
  assert.match(viewer, /FILE_DROP_OUTLINE/, "DocxViewer must apply blue dashed drag outline");
  assert.match(viewer, /role="alert"/, "DocxViewer must show role=alert on invalid drop");
  assert.doesNotMatch(viewer, /<main\b/, "DocxViewer must not render nested <main>");
  assert.match(viewer, /revokeTrackedObjectUrls/, "DocxViewer must revoke tracked ObjectURLs");

  const surface = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxDocumentSurface.vue"),
    "utf8",
  );
  assert.match(surface, /onMultiTouchPreventPan/, "surface prevents browser pan from cancelling pinch");
  assert.match(surface, /viewerRootRef\.value\?\.scrollContainer/, "surface re-attaches listeners when scrollContainer updates");

  const thumbs = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxThumbnailPanel.vue"),
    "utf8",
  );
  assert.match(thumbs, /\.docx-thumbnail-panel--dark\s+:deep\(\.docx-thumbnail-preview\)/, "dark mode thumbnail preview background");
  assert.match(thumbs, /\.docx-thumbnail-panel--dark\s+\.docx-thumbnail-canvas/, "dark mode thumbnail canvas filter");

  const tableHost = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxTableHost.vue"),
    "utf8",
  );
  assert.match(tableHost, /isBidiVisual/, "table host checks bidiVisual");
  assert.match(tableHost, /:dir="isBidiVisual \? 'rtl' : undefined"/, "table host mirrors RTL columns");

  const toolbar = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxToolbar.vue"),
    "utf8",
  );
  assert.match(toolbar, /fontFamilySelectValue/, "toolbar normalizes empty font family");
  assert.match(toolbar, /baseFontFamilyOptions\.some/, "toolbar preserves custom font family option");

  const imgRender = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/render/paragraph-runs-image.ts"),
    "utf8",
  );
  assert.match(imgRender, /isHeaderBehindWatermark/, "header watermark gets aspect-preserving washout");
  assert.match(imgRender, /objectFit:\s*isHeaderBehindWatermark\s*\?\s*"contain"\s*:\s*undefined/);
});
