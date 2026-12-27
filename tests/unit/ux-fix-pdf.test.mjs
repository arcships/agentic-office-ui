import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

const pdf = await import(new URL("../../packages/vue-pdf/dist/index.js", import.meta.url).href);

function readPdfFile(relPath) {
  return readFileSync(new URL(`../../packages/vue-pdf/${relPath}`, import.meta.url), "utf8");
}

function makeRgbaBuffer(width, height, bg = [255, 255, 255, 255]) {
  const data = new Uint8ClampedArray(width * height * 4);
  for (let i = 0; i < width * height; i += 1) {
    data[i * 4] = bg[0];
    data[i * 4 + 1] = bg[1];
    data[i * 4 + 2] = bg[2];
    data[i * 4 + 3] = bg[3];
  }
  return data;
}

function fillInkRect(data, width, x0, y0, x1, y1, color = [17, 17, 17, 255]) {
  for (let y = y0; y < y1; y += 1) {
    for (let x = x0; x < x1; x += 1) {
      const i = (y * width + x) * 4;
      data[i] = color[0];
      data[i + 1] = color[1];
      data[i + 2] = color[2];
      data[i + 3] = color[3];
    }
  }
}

test("[P0-1] CJK fallback helper stays offline-safe and detects unrendered glyphs accurately", () => {
  const fallbackSrc = readPdfFile("src/pdf/pdf-cjk-fallback.ts");
  assert.doesNotMatch(fallbackSrc, /https?:\/\//i, "must make zero external CDN requests");
  assert.match(fallbackSrc, /OFFLINE_CJK_FONT_STACK/, "defines offline system CJK font stack");
  assert.match(fallbackSrc, /createImageBitmap/, "supports CSP-safe ImageBitmap decoding");
  assert.match(fallbackSrc, /URL\.revokeObjectURL\(url\)/, "revokes temporary fallback ObjectURL");

  const runtimeSrc = readPdfFile("src/pdf/pdf-render-runtime.ts");
  assert.match(runtimeSrc, /fontFallback:\s*FontFallbackConfig \| null/, "allows optional self-hosted fontFallback override");
  assert.match(runtimeSrc, /this\.fontFallback = config\.fontFallback \?\? null/, "defaults fontFallback to null (zero CDN)");
  assert.match(runtimeSrc, /this\.applyCjkFallback\(document, pageInfo, pageIndex, blob, options\.rotation/, "composites CJK fallback in renderPage");
  assert.match(runtimeSrc, /this\.applyCjkFallback\(document, pageInfo, pageIndex, blob, 0, options\.signal\)/, "composites CJK fallback in renderThumbnail");
});

test("[P0-1] CJK glyph detector distinguishes blank CID glyphs, inked embedded glyphs, dark backgrounds, and rotation", () => {
  const page = { index: 0, width: 100, height: 100, rotation: 0 };
  const layer = {
    pageIndex: 0,
    width: 100,
    height: 100,
    glyphs: [
      { charIndex: 0, text: "中", rect: { x: 10, y: 10, width: 20, height: 24 }, unmapped: false },
      { charIndex: 1, text: "文", rect: { x: 40, y: 10, width: 20, height: 24 }, unmapped: false },
      { charIndex: 2, text: "A", rect: { x: 70, y: 10, width: 10, height: 24 }, unmapped: false },
      { charIndex: 3, text: " ", rect: { x: 80, y: 10, width: 5, height: 24 }, unmapped: false },
      { charIndex: 4, text: "合", rect: { x: 10, y: 50, width: 20, height: 24 }, unmapped: true },
    ],
  };

  assert.equal(pdf.hasMissingCjkCandidateGlyphs(layer), true);
  assert.equal(
    pdf.hasMissingCjkCandidateGlyphs({
      pageIndex: 0,
      width: 100,
      height: 100,
      glyphs: [{ charIndex: 0, text: "A", rect: { x: 0, y: 0, width: 10, height: 12 }, unmapped: false }],
    }),
    false,
  );

  // Blank white page with only "文" inked (simulates embedded glyph + missing glyph)
  const white = makeRgbaBuffer(100, 100, [255, 255, 255, 255]);
  fillInkRect(white, 100, 44, 14, 56, 30, [0, 0, 0, 255]);
  const missingLight = pdf.findUnrenderedCjkGlyphs(white, 100, 100, page, layer, 0);
  assert.deepEqual(missingLight.map((entry) => entry.glyph.text), ["中"]);
  assert.equal(missingLight[0].darkBackground, false);

  // Dark background page flags missing glyph with darkBackground: true
  const dark = makeRgbaBuffer(100, 100, [15, 23, 42, 255]);
  const missingDark = pdf.findUnrenderedCjkGlyphs(dark, 100, 100, page, {
    ...layer,
    glyphs: [layer.glyphs[0]],
  }, 0);
  assert.equal(missingDark.length, 1);
  assert.equal(missingDark[0].darkBackground, true);

  // 90° rotated page maps canonical (10,10,20,24) -> display (66,10,24,20)
  const rotated = makeRgbaBuffer(100, 100, [255, 255, 255, 255]);
  fillInkRect(rotated, 100, 70, 14, 86, 26, [0, 0, 0, 255]);
  const missingRot = pdf.findUnrenderedCjkGlyphs(rotated, 100, 100, page, {
    ...layer,
    glyphs: [layer.glyphs[0]],
  }, 90);
  assert.equal(missingRot.length, 0, "inked rotated CJK glyph must be detected at rotated coordinates");
});

test("[P0-1] runtime renderPage falls back safely when canvas is unavailable in Node", async () => {
  const runtime = pdf.createPdfRenderRuntime({ runtimeId: "cjk-node-fallback" });
  const rawBlob = new Blob(["png-bytes"], { type: "image/png" });
  const native = {
    id: "cjk-native",
    pageCount: 1,
    pages: [{ index: 0, size: { width: 595, height: 842 }, rotation: 0 }],
  };
  runtime.engine = {
    openDocumentBuffer() {
      return { abort() {}, async toPromise() { return native; } };
    },
    renderPage() {
      return { abort() {}, async toPromise() { return rawBlob; } };
    },
    getPageGeometry() {
      return {
        abort() {},
        async toPromise() {
          return {
            runs: [{
              charStart: 0,
              rect: { x: 40, y: 60, width: 20, height: 24 },
              glyphs: [{ x: 40, y: 60, width: 20, height: 24, flags: 0 }],
            }],
          };
        },
      };
    },
    getTextSlices() {
      return { abort() {}, async toPromise() { return ["中"]; } };
    },
    destroy() {
      return { abort() {}, async toPromise() { return true; } };
    },
  };

  const doc = await runtime.openDocument(new ArrayBuffer(8));
  const out = await runtime.renderPage(doc, 0, { scale: 1, rotation: 0, dpr: 1 });
  assert.equal(out, rawBlob);
  await runtime.dispose();
});

test("[P1-10] rotated pages keep exact render/transform agreement and rotation-aware fit zoom", () => {
  const viewerSrc = readPdfFile("src/components/PdfViewer.vue");
  const surfaceSrc = readPdfFile("src/components/PdfSurface.vue");

  // PdfViewer computeFitZoom must account for active page intrinsic rotation + user rotation
  assert.match(
    viewerSrc,
    /const page = pages\?\.\[Math\.max\(0, activePage\.value - 1\)\] \?\? pages\?\.\[0\]/,
    "computeFitZoom inspects the active page instead of hardcoding pages[0]",
  );
  assert.match(
    viewerSrc,
    /const quarterTurns = \(\(page\.rotation \+ rotation\.value\) \/ 90\) % 4[\s\S]*?const displayWidth = quarterTurns % 2 \? page\.height : page\.width/,
    "computeFitZoom swaps width/height for 90°/270° rotated pages",
  );

  // PdfSurface pageImgStyle must not squish rotated landscape pages with maxWidth: 100% + fixed height
  assert.match(
    surfaceSrc,
    /function pageImgStyle[\s\S]*?maxWidth:\s*"none"/,
    "PdfSurface pageImgStyle preserves rotated aspect ratio",
  );

  // Runtime render parameters remain exact across all 4 angles
  for (const [pageRot, userRot, expectedTotal, swap] of [
    [0, 0, 0, false],
    [90, 0, 90, true],
    [90, 90, 180, false],
    [270, 0, 270, true],
  ]) {
    const params = pdf.resolvePdfPageRenderParameters(
      { width: 595, height: 842, rotation: pageRot },
      { scale: 1, rotation: userRot, dpr: 1 },
    );
    assert.equal(params.rotation, expectedTotal);
    assert.equal(params.pixelWidth, swap ? 842 : 595);
    assert.equal(params.pixelHeight, swap ? 595 : 842);
  }
});

test("[P1-11] PdfSurface region mode disables native selection, handles margin drags, and commits on pointerup", () => {
  const surfaceSrc = readPdfFile("src/components/PdfSurface.vue");

  assert.match(surfaceSrc, /:data-selection-mode="selectionMode"/);
  assert.match(surfaceSrc, /\.pdf-surface\[data-selection-mode="region"\][\s\S]*?user-select:\s*none/);
  assert.match(surfaceSrc, /\.pdf-surface\[data-selection-mode="region"\] \.pdf-surface__text-layer[\s\S]*?user-select:\s*none/);
  assert.match(surfaceSrc, /\.pdf-surface__page-img[\s\S]*?-webkit-user-drag:\s*none/);
  assert.match(surfaceSrc, /@pointerdown="onScrollSurfacePointerDown"/);
  assert.match(surfaceSrc, /window\.getSelection\?\.\(\)\?\.removeAllRanges\?\.\(\)/);
  assert.match(surfaceSrc, /emit\("regionDraftChange", \{ phase: "change", region: \{ space: "page", pageIndex: gesture\.pageIndex, rect \} \}\)/);
  assert.match(surfaceSrc, /confirmDraft\(createPdfRegionReferenceDraft\(context, \{ space: "page", pageIndex: gesture\.pageIndex, rect \}\), trigger\)/);
});

test("[P1-17] PdfViewer spread mode computes side-by-side auto-fit scaling, centers both pages, and closes actions menu on active layout click", () => {
  const viewerSrc = readPdfFile("src/components/PdfViewer.vue");
  const toolbarSrc = readPdfFile("src/components/PdfViewerToolbar.vue");

  assert.match(viewerSrc, /const viewerViewportWidth = ref\(0\)/);
  assert.match(viewerSrc, /const spreadAutoFitScale = computed<number \| null>/);
  assert.match(viewerSrc, /const effectiveZoom = computed<number>/);
  assert.match(viewerSrc, /const availableWidth = Math\.max\(1, width - 52\)/);
  assert.match(viewerSrc, /const round = pageLayoutMode\.value === "spread" \? Math\.floor : Math\.round/);
  assert.match(viewerSrc, /width: stackWidth/);
  assert.match(viewerSrc, /\.pdf-page-stage--stacked\s*\{[^}]*overflow:\s*hidden;/);
  assert.match(viewerSrc, /:data-spread-scale="pageLayoutMode === 'spread' \? effectiveZoom : undefined"/);
  assert.match(viewerSrc, /scale:\s*effectiveZoom\.value/);
  assert.match(viewerSrc, /pageBitmapStyle\(facingPageNumber,\s*effectiveZoom\)/);

  // Clicking the already-active layout radio item must still close the actions menu
  assert.match(
    toolbarSrc,
    /function selectLayout\(layout: PdfPageLayout\): void \{\s*if \(props\.disabled \|\| props\.pageLayoutDisabled\) return\s*closeActions\(\)\s*if \(layout !== props\.pageLayout\) emit\("update:pageLayout", layout\)\s*\}/,
  );
});

test("[P1-20] PdfSurface & PdfViewer touch pinch zoom handles narrow containers and async frame mount", () => {
  const surfaceSrc = readPdfFile("src/components/PdfSurface.vue");
  const viewerSrc = readPdfFile("src/components/PdfViewer.vue");

  // Narrow containers (< 768px) default navOpen closed so overlay sidebar cannot swallow touch pointers
  assert.match(surfaceSrc, /const NARROW_CONTAINER_BREAKPOINT_PX = 768/);
  assert.match(surfaceSrc, /function syncNavForContainerWidth\(width: number\)/);
  assert.match(surfaceSrc, /resizeObserver\.observe\(shell\)/);

  // Pinch cancels in-progress text selection and works for both controlled and uncontrolled zoom
  assert.match(surfaceSrc, /if \(touchGestures\.isPinching && selectionGesture\)/);
  assert.match(surfaceSrc, /if \(props\.zoom === undefined\) \{[\s\S]*?internalZoom\.value = clamped/);

  // PdfViewer attaches touch listeners whenever frameRef mounts asynchronously
  assert.match(viewerSrc, /function attachFrameObserver\(\): void[\s\S]*?addEventListener\("pointerdown", onTouchPointerDown/);
  assert.match(viewerSrc, /watch\(frameRef, \(\) => \{[\s\S]*?attachFrameObserver\(\)/);
});

test("[P1-21] A11y, dark mode thumbnails, centered error state, thumbnail auto-scroll, ObjectURL revocation, and annotation dialog", () => {
  const surfaceSrc = readPdfFile("src/components/PdfSurface.vue");
  const viewerSrc = readPdfFile("src/components/PdfViewer.vue");
  const editorSrc = readPdfFile("src/components/PdfEditor.vue");
  const thumbSrc = readPdfFile("src/components/PdfThumbnailStrip.vue");

  // aria-prohibited-attr & landmark-unique: role="group" + unique per-page label on interaction layers
  assert.match(surfaceSrc, /class="pdf-surface__interaction"\s+role="group"/);
  assert.match(surfaceSrc, /:aria-label="`\$\{selectionMode === 'region' \? m\.pdf\.surface\.selectionRegion : m\.pdf\.surface\.selectionText\} \(\$\{pageLabelFor\(pageIndex\)\}\)`"/);
  assert.match(viewerSrc, /class="pdf-viewer__selection-layer"\s+data-testid="pdf-selection-layer"\s+role="region"/);

  // scrollable-region-focusable & no nested <main> landmark inside PdfViewer
  assert.match(viewerSrc, /class="pdf-frame-wrap"[\s\S]*?tabindex="0"/);
  assert.doesNotMatch(viewerSrc, /<main[\s>]/);

  // Dark mode thumbnails match page filter (sibling selector on .pdf-surface-shell)
  assert.match(surfaceSrc, /\.pdf-surface-shell\.pdf-surface--dark \.pdf-surface__nav :deep\(\.thumbnail__img\)/);
  assert.match(surfaceSrc, /\.pdf-surface-shell\.pdf-surface--dark \.pdf-surface__nav :deep\(\.thumbnail__placeholder\)/);

  // Centered OfficeErrorState on wide viewports
  assert.match(viewerSrc, /\.pdf-state\s*\{[\s\S]*?display:\s*flex;[\s\S]*?align-items:\s*center;[\s\S]*?justify-content:\s*center;/);
  assert.match(surfaceSrc, /\.pdf-surface__error\s*\{[\s\S]*?display:\s*flex;[\s\S]*?align-items:\s*center;[\s\S]*?justify-content:\s*center;/);

  // Thumbnail strip auto-scrolls to active page on jump
  assert.match(thumbSrc, /function scrollActiveThumbnailIntoView\(page: number\)/);
  assert.match(thumbSrc, /watch\(\s*\(\) => \[props\.activePage, props\.pageCount\]/);

  // ObjectURL revocation coverage
  assert.match(editorSrc, /function revokeUploadedObjectUrl\(\): void/);
  assert.match(editorSrc, /onBeforeUnmount\(\(\) => \{\s*revokeUploadedObjectUrl\(\)/);
  assert.match(viewerSrc, /flushDownloadRevokes\(\)/);
  assert.match(viewerSrc, /loadError\.value = localizedError[\s\S]*?replaceFacingImage\(\)/);
  assert.match(surfaceSrc, /flushDownloadRevokes\(\)/);

  // Editable annotation dialog opens reliably without blocking writable AcroForm inputs
  assert.match(surfaceSrc, /pdf-surface__annotation-hit--interactive/);
  assert.match(surfaceSrc, /annotation\.kind === 'annotation' \|\| \(annotation\.kind === 'widget' && !formWritesAvailable\)/);
  assert.match(surfaceSrc, /\.pdf-surface__overlay:has\(\.pdf-surface__annotation-hit--interactive\)\s*\{\s*z-index:\s*4;\s*\}/);
  assert.match(surfaceSrc, /\.pdf-surface__form-layer\s*\{[^}]*z-index:\s*5;/);
  assert.match(surfaceSrc, /data-testid="pdf-surface-annotation-contents-input"/);
  assert.match(surfaceSrc, /data-testid="pdf-surface-annotation-save"/);
  assert.match(surfaceSrc, /updateAnnotationAppearance\(target\.pageIndex, target\.annotation\.id, patch\)/);
});

test("[P2-leak] pdf-render-runtime captures and revokes upstream worker script Blob URLs on dispose and resetFailedEngine", async () => {
  const runtimeSrc = readPdfFile("src/pdf/pdf-render-runtime.ts");
  assert.match(runtimeSrc, /private readonly workerScriptUrls = new WeakMap<PdfiumEngine, string\[\]>\(\)/);
  assert.match(runtimeSrc, /URL\.createObjectURL = captureWrapper/);
  assert.match(runtimeSrc, /finally\s*\{\s*if \(patched && originalCreate\)/);
  assert.match(runtimeSrc, /revokeWorkerScriptUrls\(urls\)/);

  // Behavioral check: runtime drains & revokes tracked worker Blob URLs on dispose
  const revoked = [];
  const origRevoke = URL.revokeObjectURL;
  URL.revokeObjectURL = (url) => {
    revoked.push(url);
  };
  try {
    const runtime = pdf.createPdfRenderRuntime({ runtimeId: "worker-url-leak" });
    const fakeEngine = {
      destroy() {
        return { abort() {}, async toPromise() { return true; } };
      },
    };
    runtime.engine = fakeEngine;
    runtime.workerScriptUrls.set(fakeEngine, ["blob:fake-pdfium-worker", "blob:fake-encoder-worker"]);
    await runtime.dispose();
    assert.deepEqual(revoked, ["blob:fake-pdfium-worker", "blob:fake-encoder-worker"]);
  } finally {
    URL.revokeObjectURL = origRevoke;
  }

  // Also verify resetFailedEngine revokes worker Blob URLs after failed engine destroy
  const revokedOnReset = [];
  URL.revokeObjectURL = (url) => {
    revokedOnReset.push(url);
  };
  try {
    const runtime = pdf.createPdfRenderRuntime({ runtimeId: "worker-url-reset" });
    const fakeEngine = {
      destroy() {
        return { abort() {}, async toPromise() { return true; } };
      },
    };
    runtime.engine = fakeEngine;
    runtime.workerScriptUrls.set(fakeEngine, ["blob:failed-pdfium", "blob:failed-encoder"]);
    runtime.resetFailedEngine(fakeEngine);
    await new Promise((resolve) => setTimeout(resolve, 10));
    assert.deepEqual(revokedOnReset, ["blob:failed-pdfium", "blob:failed-encoder"]);
  } finally {
    URL.revokeObjectURL = origRevoke;
  }
});

test("[peak-perf] shared ref-counted PDFium engine pool reuses across mounts, evicts on failure, and disposes cleanly", async () => {
  const viewerSrc = readPdfFile("src/components/PdfViewer.vue");
  const surfaceSrc = readPdfFile("src/components/PdfSurface.vue");
  assert.match(viewerSrc, /createPdfRenderRuntime\(\{[\s\S]*?reuseEngine:\s*true/);
  assert.match(surfaceSrc, /createPdfRenderRuntime\(\{[\s\S]*?reuseEngine:\s*true/);

  const origWorker = globalThis.Worker;
  const origCreate = URL.createObjectURL;
  const origRevoke = URL.revokeObjectURL;
  const createdUrls = [];
  const revokedUrls = [];
  let workerCount = 0;
  let terminatedCount = 0;
  let nextUrlId = 1;

  class FakeWorker {
    constructor(url) {
      this.url = url;
      this.listeners = new Map();
      this.terminated = false;
      workerCount += 1;
      // Signal worker ready asynchronously isn't required since we don't await WASM init.
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    postMessage() {}
    terminate() {
      if (!this.terminated) {
        this.terminated = true;
        terminatedCount += 1;
      }
    }
  }

  globalThis.Worker = FakeWorker;
  URL.createObjectURL = (obj) => {
    const url = `blob:pool-test-${nextUrlId++}`;
    createdUrls.push({ url, type: obj?.type ?? "" });
    return url;
  };
  URL.revokeObjectURL = (url) => {
    revokedUrls.push(url);
  };

  try {
    // 1. Two runtimes with reuseEngine: true share the exact same engine & workers.
    const r1 = pdf.createPdfRenderRuntime({ runtimeId: "pool-1", wasmUrl: "https://test.local/pdfium.wasm", reuseEngine: true });
    const r2 = pdf.createPdfRenderRuntime({ runtimeId: "pool-2", wasmUrl: "https://test.local/pdfium.wasm", reuseEngine: true });
    const e1 = r1.getEngine();
    const e2 = r2.getEngine();
    assert.equal(e1, e2, "two runtimes with identical key share one PDFium engine");
    assert.equal(r1.sharedEntry, r2.sharedEntry);
    assert.equal(r1.sharedEntry.refCount, 2);
    assert.equal(createdUrls.length, 2, "only 1 PDFium + 1 encoder script Blob URL created");
    assert.equal(URL.createObjectURL !== origCreate, true, "test spy active");

    // 2. Disposing r1 keeps shared engine alive while r2 holds a ref.
    await r1.dispose();
    assert.equal(r2.sharedEntry.refCount, 1);
    assert.equal(r2.sharedEntry.disposed, false);
    assert.equal(revokedUrls.length, 0, "worker Blob URLs must stay live while r2 is active");

    // 3. Disposing r2 parks the engine idle (not immediately revoked) with unref'd timer.
    await r2.dispose();
    assert.equal(revokedUrls.length, 0, "idle engine stays warm for TTL reuse");

    // 4. Re-acquiring while idle reuses the exact same parked engine.
    const r3 = pdf.createPdfRenderRuntime({ runtimeId: "pool-3", wasmUrl: "https://test.local/pdfium.wasm", reuseEngine: true });
    const e3 = r3.getEngine();
    assert.equal(e3, e1, "warm idle engine is reused on remount");
    assert.equal(createdUrls.length, 2, "no extra Blob URLs allocated on remount");
    assert.equal(r3.sharedEntry.idleTimer, undefined, "idle timer cleared on re-acquire");

    // 5. Failure eviction removes broken engine from pool and revokes its Blob URLs.
    const brokenEntry = r3.sharedEntry;
    brokenEntry.engine.destroy = () => ({ abort() {}, async toPromise() { return true; } });
    r3.resetFailedEngine(e3);
    await new Promise((resolve) => setTimeout(resolve, 10));
    assert.equal(brokenEntry.disposed, true);
    assert.equal(revokedUrls.length, 2, "failure eviction revokes both captured worker Blob URLs");
    await r3.dispose();

    // 6. Fresh runtime after failure gets a new engine; disposeSharedPdfiumEngines() clears it to 0.
    const r4 = pdf.createPdfRenderRuntime({ runtimeId: "pool-4", wasmUrl: "https://test.local/pdfium.wasm", reuseEngine: true });
    const e4 = r4.getEngine();
    assert.notEqual(e4, e1, "new runtime after failure eviction creates a fresh engine");
    assert.equal(createdUrls.length, 4);
    e4.destroy = () => ({ abort() {}, async toPromise() { return true; } });
    await r4.dispose();
    await pdf.disposeSharedPdfiumEngines();
    assert.equal(revokedUrls.length, 4, "disposeSharedPdfiumEngines revokes all remaining idle worker Blob URLs");
    assert.equal(createdUrls.length - revokedUrls.length, 0, "net unrevoked worker Blob URLs is strictly 0");
  } finally {
    await pdf.disposeSharedPdfiumEngines();
    globalThis.Worker = origWorker;
    URL.createObjectURL = origCreate;
    URL.revokeObjectURL = origRevoke;
  }
});

test("[UI-parity #182/#199] PdfViewer resolves initial fit-width after frame mount and reconciles load zoom races", () => {
  const viewerSrc = readPdfFile("src/components/PdfViewer.vue");
  assert.match(
    viewerSrc,
    /if\s*\(frame\.clientWidth\s*<=\s*0\s*\|\|\s*\(mode\s*===\s*"fit-page"\s*&&\s*frame\.clientHeight\s*<=\s*0\)\)\s*return\s+null/,
    "computeFitZoom guards zero-sized scroll frames",
  );
  assert.match(
    viewerSrc,
    /isConvertedFromLegacy\.value\s*=\s*Boolean\(verified\.isConvertedFromLegacy\)[\s\S]*?await nextTick\(\)\s*task\.assertCurrent\(\)\s*applyInitialZoom\(\)\s*await renderCurrentPage\(requestId,\s*task\.signal,\s*true\)/,
    "load() waits for frame mount before resolving initial fit zoom",
  );
  assert.match(
    viewerSrc,
    /isLoading\.value\s*=\s*false\s*if\s*\(\s*renderDocument\.value\s*&&\s*Math\.abs\(renderedDisplayZoom\.value\s*-\s*effectiveZoom\.value\)\s*>=\s*0\.0005\s*\)\s*\{\s*void renderCurrentPage\(requestId\)\s*\}/,
    "load() finally block reconciles zoom changes that occurred while isLoading was true",
  );
});
