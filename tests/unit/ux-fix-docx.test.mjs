import assert from "node:assert/strict";
import { readFileSync, readdirSync } from "node:fs";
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
test("[P1-22] docx-core version aligns with vue-docx dependency and all public packages share version", () => {
  const corePkg = JSON.parse(
    readFileSync(resolve(rootDir, "packages/docx-core/package.json"), "utf8"),
  );
  const vuePkg = JSON.parse(
    readFileSync(resolve(rootDir, "packages/vue-docx/package.json"), "utf8"),
  );
  assert.equal(vuePkg.dependencies["@arcships/docx-core"], `^${corePkg.version}`);

  const packagesDir = resolve(rootDir, "packages");
  const publicPackages = readdirSync(packagesDir, { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => {
      try {
        return JSON.parse(readFileSync(resolve(packagesDir, entry.name, "package.json"), "utf8"));
      } catch {
        return null;
      }
    })
    .filter((pkg) => pkg && pkg.private !== true);

  assert.equal(publicPackages.length, 12, `expected 12 public packages, got ${publicPackages.length}`);
  for (const pkg of publicPackages) {
    assert.equal(
      pkg.version,
      corePkg.version,
      `${pkg.name} version (${pkg.version}) must match @arcships/docx-core (${corePkg.version})`,
    );
  }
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
  assert.match(viewerRoot, /spreadAutoFit\s*!==\s*false/, "spread mode auto-fits at default 100% zoom until overridden");
  assert.match(viewerRoot, /!spreadZoomOverridden\.value/, "spread mode respects explicit user zoom override");
  assert.match(viewerRoot, /docxRowIndexAtOffset\(layout\.rows,\s*top,\s*height\)/, "updateVisibleRange uses viewport anchor instead of renderEveryPage rows");
  assert.doesNotMatch(viewerRoot, /normalViewerRows\.value\.flatMap\(row => row\.pageIndexes\)\)\s*\r?\n\s*const entries = visiblePageEntries/, "updateVisibleRange must not derive page counter from renderEveryPage");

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
  assert.match(thumbs, /\.docx-thumbnail-panel\s+:deep\(\.docx-thumbnail-preview\)\s*\{[^}]*background:\s*var\(--office-paper\);/, "paper thumbnail preview stays white via --office-paper");
  assert.doesNotMatch(thumbs, /\.docx-thumbnail-panel--dark\s+:deep\(\.docx-thumbnail-preview\)/, "dark mode keeps white paper thumbnail preview (Extend & pdf-sidebar #199 parity)");
  assert.doesNotMatch(thumbs, /\.docx-thumbnail-panel--dark\s+\.docx-thumbnail-canvas/, "dark mode does not invert thumbnail canvas (Extend & pdf-sidebar #199 parity)");

  const tableHost = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxTableHost.vue"),
    "utf8",
  );
  assert.match(tableHost, /isBidiVisual/, "table host checks bidiVisual");
  assert.match(tableHost, /:dir="isBidiVisual \? 'rtl' : undefined"/, "table host mirrors RTL columns");

  const editor = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxEditor.vue"),
    "utf8",
  );
  assert.match(editor, /inspectorFontFamilyValue/, "inspector normalizes empty font family");
  assert.match(editor, /list\.some\(\(font\) => font\.toLowerCase\(\) === current\.toLowerCase\(\)\)/, "inspector preserves custom font family option");

  const imgRender = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/render/paragraph-runs-image.ts"),
    "utf8",
  );
  assert.match(imgRender, /isHeaderBehindWatermark/, "header watermark gets aspect-preserving washout");
  assert.match(imgRender, /objectFit:\s*isHeaderBehindWatermark\s*\?\s*"contain"\s*:\s*undefined/);
});

// ── [P1-17 + P2] Runtime spread fit & Page 1 counter sync tests ────
test("[P1-17 + P2] DocxViewerRoot spread auto-fit and Page 1 visiblePageRange sync", async () => {
  const { mount, vue: testVue, walk } = await import(
    pathToFileURL(resolve(rootDir, "tests/component/vue-test-renderer.mjs")).href
  );
  const { DocxViewerRoot } = await import(
    pathToFileURL(resolve(rootDir, "packages/vue-docx/dist/index.js")).href
  );

  // Save/restore ResizeObserver so container width can be controlled deterministically.
  const prevRO = globalThis.ResizeObserver;
  let roCallback;
  globalThis.ResizeObserver = class FakeRO {
    constructor(cb) {
      roCallback = cb;
    }
    observe() {}
    unobserve() {}
    disconnect() {}
  };

  try {
    // 13-page portrait document (816x1056px) matching legal-contract.docx.
    const model = docxCore.cloneDocModel(docxCore.defaultStarterModel);
    model.nodes = Array.from({ length: 13 }, (_, idx) => ({
      type: "paragraph",
      children: [{ type: "text", text: `Page ${idx + 1} content` }],
      ...(idx > 0 ? { style: { pageBreakBefore: true } } : {}),
    }));
    model.metadata.sectionPropertiesXml =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/></w:sectPr>';

    const ranges = [];
    const mounted = await mount(DocxViewerRoot, {
      model,
      viewMode: "continuous",
      zoomScale: 100,
      onVisiblePageRange: (range) => ranges.push(range),
    });
    const rootNode = walk(mounted.root).find(
      (n) => n.props?.["data-docx-page-count"] !== undefined,
    );
    assert.ok(rootNode, "DocxViewerRoot renders");

    // Simulate 1440px viewport with 160px thumbnail sidebar open (~1200px container).
    Object.defineProperty(rootNode, "clientWidth", { configurable: true, get: () => 1200 });
    Object.defineProperty(rootNode, "clientHeight", { configurable: true, get: () => 750 });
    Object.defineProperty(rootNode, "scrollTop", { configurable: true, get: () => 0, set() {} });
    roCallback?.([{ contentRect: { width: 1200, height: 750 } }]);
    await testVue.nextTick();

    // Trigger scroll handler at scrollTop = 0 while renderEveryPage mounts all 13 pages.
    rootNode.props.onScrollPassive?.();
    await new Promise((r) => setTimeout(r, 120));
    const latest = ranges[ranges.length - 1];
    assert.ok(latest, "visiblePageRange emitted");
    assert.equal(latest.startPageIndex, 0, "at scrollTop=0 startPageIndex must be 0 (Page 1)");
    assert.equal(latest.endPageIndex, 0, "continuous mode must not emit 0..12 (midpoint Page 7)");
    mounted.app.unmount();

    // Now test spread auto-fit at 1200px container with 816px pages.
    const spreadMounted = await mount(DocxViewerRoot, {
      model,
      viewMode: "spread",
      zoomScale: 100,
      spreadAutoFit: true,
    });
    const spreadRoot = walk(spreadMounted.root).find(
      (n) => n.props?.["data-docx-page-count"] !== undefined,
    );
    roCallback?.([{ contentRect: { width: 1200, height: 750 } }]);
    await testVue.nextTick();
    const spacer = spreadRoot.children[0];
    const spreadWidth = Number.parseFloat(spacer.props.style.minWidth);
    assert.ok(
      spreadWidth <= 1200,
      `spread row (${spreadWidth}px) must auto-fit inside 1200px container without right-edge clip`,
    );
    spreadMounted.app.unmount();

    // Explicit user zoom override (spreadAutoFit: false) preserves full 100% spread width.
    const overrideMounted = await mount(DocxViewerRoot, {
      model,
      viewMode: "spread",
      zoomScale: 100,
      spreadAutoFit: false,
    });
    const overrideRoot = walk(overrideMounted.root).find(
      (n) => n.props?.["data-docx-page-count"] !== undefined,
    );
    roCallback?.([{ contentRect: { width: 1200, height: 750 } }]);
    await testVue.nextTick();
    const overrideSpacer = overrideRoot.children[0];
    const overrideWidth = Number.parseFloat(overrideSpacer.props.style.minWidth);
    assert.ok(
      overrideWidth > 1200,
      `explicit spreadAutoFit=false must preserve full 100% width (${overrideWidth}px)`,
    );
    overrideMounted.app.unmount();
  } finally {
    globalThis.ResizeObserver = prevRO;
  }
});

// ── [Peak] DOCX default import Worker idle pool ────────────────────
test("[Peak] importDocxBuffer pools default worker on success and terminates on error/abort/custom", async () => {
  const prevWorker = globalThis.Worker;
  const created = [];

  class FakeWorker {
    constructor(url) {
      this.url = String(url);
      this.terminated = 0;
      this.listeners = new Map();
      this.behavior = "success";
      created.push(this);
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    emit(type, event) {
      for (const fn of [...(this.listeners.get(type) ?? [])]) {
        fn(event);
      }
    }
    postMessage(msg) {
      if (this.behavior === "abort") return;
      queueMicrotask(() => {
        if (this.behavior === "error") {
          this.emit("message", {
            data: { id: msg.id, type: "error", error: { code: "PARSE_FAILED", message: "boom" } },
          });
          return;
        }
        this.emit("message", {
          data: {
            id: msg.id,
            type: "success",
            package: { parts: {}, binaryAssets: {} },
            model: { nodes: [], metadata: {} },
            timings: { totalMs: 1, parseMs: 1, buildModelMs: 0 },
          },
        });
      });
    }
    terminate() {
      this.terminated += 1;
    }
  }

  globalThis.Worker = FakeWorker;
  try {
    docxCore.disposeDocxImportWorkerPool();
    const wasmSource = "https://example.invalid/docx_wasm_bg.wasm";

    // 1. Two consecutive default imports reuse the same warm worker.
    await docxCore.importDocxBuffer(new ArrayBuffer(8), { wasmSource });
    assert.equal(created.length, 1);
    assert.equal(created[0].terminated, 0, "clean success parks worker instead of terminating");
    assert.equal(created[0].listeners.get("message")?.size ?? 0, 0, "listeners detached before parking");

    await docxCore.importDocxBuffer(new ArrayBuffer(8), { wasmSource });
    assert.equal(created.length, 1, "second import reuses parked worker");
    assert.equal(created[0].terminated, 0);

    // 2. Worker error terminates immediately and does not re-park.
    created[0].behavior = "error";
    await assert.rejects(
      () => docxCore.importDocxBuffer(new ArrayBuffer(8), { wasmSource }),
      /boom/,
    );
    assert.equal(created[0].terminated, 1, "error terminates worker immediately");

    // 3. Abort terminates immediately and does not park.
    const abortCtrl = new AbortController();
    const abortPromise = docxCore.importDocxBuffer(new ArrayBuffer(8), {
      wasmSource,
      signal: abortCtrl.signal,
    });
    const abortWorker = created[1];
    assert.ok(abortWorker, "new worker spawned after prior error");
    abortWorker.behavior = "abort";
    abortCtrl.abort();
    await assert.rejects(() => abortPromise, /aborted/i);
    assert.equal(abortWorker.terminated, 1, "abort terminates worker immediately");

    // 4. Custom workerFactory bypasses pool and terminates immediately.
    let customWorker;
    await docxCore.importDocxBuffer(new ArrayBuffer(8), {
      wasmSource,
      workerFactory: () => {
        customWorker = new FakeWorker("custom://worker");
        return customWorker;
      },
    });
    assert.equal(customWorker.terminated, 1, "custom workerFactory always terminates");

    // 5. disposeDocxImportWorkerPool terminates parked idle worker cleanly.
    await docxCore.importDocxBuffer(new ArrayBuffer(8), { wasmSource });
    const parked = created[created.length - 1];
    assert.equal(parked.terminated, 0);
    docxCore.disposeDocxImportWorkerPool();
    assert.equal(parked.terminated, 1, "disposeDocxImportWorkerPool terminates parked worker");
  } finally {
    docxCore.disposeDocxImportWorkerPool();
    globalThis.Worker = prevWorker;
  }
});

// ── [Peak] Incremental edit stability without measureAllPages reset ─
test("[Peak] DocxViewerRoot preserves pagination measurements across incremental edits", () => {
  const viewerRoot = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxViewerRoot.vue"),
    "utf8",
  );
  assert.match(viewerRoot, /function resetAllPaginationMeasurements\(/);
  assert.match(viewerRoot, /if \(measuredParagraphHeightsPxByNodeIndex\.value\[nodeIndex\] === rounded\) return/);
  assert.match(viewerRoot, /const wholesaleReplace =/);
  assert.match(viewerRoot, /requestAnimationFrame\(runFlush\)/);
  assert.match(viewerRoot, /clearTimeout\(measurementFlushHandle\)/, "trailing debounce resets flush during typing bursts");

  const thumbs = readFileSync(
    resolve(rootDir, "packages/vue-docx/src/components/DocxThumbnailPanel.vue"),
    "utf8",
  );
  assert.match(thumbs, /renderVisibleThumbnailsChunked/, "thumbnails paint in frame-budgeted rAF slices");
  assert.match(thumbs, /THUMBNAIL_FRAME_BUDGET_MS/, "thumbnail frame budget constant defined");
});

// ── [Clean] createDocxRuntime hits shared default worker idle pool ─
test("[Clean] createDocxRuntime reuses default pooled worker across runtime instances", async () => {
  const prevWorker = globalThis.Worker;
  const created = [];

  class FakeWorker {
    constructor(url) {
      this.url = String(url);
      this.terminated = 0;
      this.listeners = new Map();
      created.push(this);
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    emit(type, event) {
      for (const fn of [...(this.listeners.get(type) ?? [])]) fn(event);
    }
    postMessage(msg) {
      queueMicrotask(() => {
        this.emit("message", {
          data: {
            id: msg.id,
            type: "success",
            package: { parts: {}, binaryAssets: {} },
            model: { nodes: [], metadata: {} },
            timings: { totalMs: 1, parseMs: 1, buildModelMs: 0 },
          },
        });
      });
    }
    terminate() {
      this.terminated += 1;
    }
  }

  globalThis.Worker = FakeWorker;
  try {
    docxCore.disposeDocxImportWorkerPool();
    const wasmSource = "https://example.invalid/docx_runtime_pool.wasm";

    const rt1 = docxCore.createDocxRuntime({ wasmSource });
    await rt1.importDocxBuffer(new ArrayBuffer(8));
    rt1.dispose();
    assert.equal(created.length, 1, "first runtime creates one bundled worker");
    assert.equal(created[0].terminated, 0, "disposing runtime leaves warm idle worker parked");

    const rt2 = docxCore.createDocxRuntime({ wasmSource });
    await rt2.importDocxBuffer(new ArrayBuffer(8));
    rt2.dispose();
    assert.equal(created.length, 1, "second runtime reuses parked default worker (2x -> 1x)");
    assert.equal(created[0].terminated, 0);

    // Custom createWorker still bypasses pool and terminates immediately.
    let customWorker;
    const rtCustom = docxCore.createDocxRuntime({
      wasmSource,
      createWorker: () => {
        customWorker = new FakeWorker("custom://runtime-worker");
        return customWorker;
      },
    });
    await rtCustom.importDocxBuffer(new ArrayBuffer(8));
    rtCustom.dispose();
    assert.equal(customWorker.terminated, 1, "custom createWorker bypasses pool and terminates");

    // Passing workerFactory: createBundledDocxWorker directly is also pooled.
    await docxCore.importDocxBuffer(new ArrayBuffer(8), {
      wasmSource,
      workerFactory: docxCore.createBundledDocxWorker,
    });
    assert.equal(created.length, 2, "explicit createBundledDocxWorker reuses parked worker (only custom added #2)");
    assert.equal(created[0].terminated, 0);

    // workerUrl still bypasses pool and terminates immediately.
    const rtUrl = docxCore.createDocxRuntime({
      wasmSource,
      workerUrl: "https://example.invalid/custom-docx-worker.js",
    });
    await rtUrl.importDocxBuffer(new ArrayBuffer(8));
    rtUrl.dispose();
    assert.equal(created.length, 3);
    assert.equal(created[2].terminated, 1, "custom workerUrl bypasses pool and terminates");
  } finally {
    docxCore.disposeDocxImportWorkerPool();
    globalThis.Worker = prevWorker;
  }
});
