<template>
  <div class="page" data-testid="docx-surface-page">
    <header class="page-header">
      <div>
        <h1>DOCX Surface — 最小嵌入组件</h1>
        <p class="desc">
          只负责渲染分页文档面 + 批注 gutter，无 toolbar / 缩略图 / 文件加载 / 外壳。
          所有控制按钮由宿主自行实现，通过 props / expose 驱动。
        </p>
      </div>
    </header>

    <div class="toolbar-zone">
      <label class="ctrl">
        示例文档
        <select v-model="selectedSample" data-testid="docx-surface-sample-select" @change="loadSelectedSample">
          <option v-for="sample in samples" :key="sample.file" :value="sample.file">{{ sample.label }}</option>
        </select>
      </label>
      <button data-testid="docx-surface-load-sample" @click="loadSelectedSample">打开</button>

      <span class="sep" />

      <label class="ctrl">
        选择模式
        <select v-model="selectionMode" data-testid="docx-reference-selection-mode">
          <option value="content">文字</option>
          <option value="object">对象 / 页面</option>
          <option value="region">区域</option>
        </select>
      </label>

      <span class="sep" />

      <label class="ctrl">
        <input v-model="showTrackedChanges" data-testid="docx-surface-show-tracked-changes" type="checkbox" />
        修订
      </label>
      <label class="ctrl">
        <input v-model="showComments" data-testid="docx-surface-show-comments" type="checkbox" />
        批注
      </label>

      <span class="sep" />

      <div class="ctrl zoom-group">
        <button :disabled="!ready || fitWidth || zoom <= 0.5" @click="zoomDown">−</button>
        <span class="zoom-value">{{ Math.round(zoom * 100) }}%</span>
        <button :disabled="!ready || fitWidth || zoom >= 2" @click="zoomUp">+</button>
      </div>

      <span class="sep" />

      <div class="ctrl page-group">
        <button :disabled="!ready" @click="surfaceRef?.scrollToPage(0)">⏮</button>
        <button :disabled="!ready" @click="surfaceRef?.scrollToPage(Math.max(0, currentPage - 1))">◀</button>
        <span class="page-value">{{ currentPage + 1 }} / {{ totalPages }}</span>
        <button :disabled="!ready" @click="surfaceRef?.scrollToPage(Math.min(totalPages - 1, currentPage + 1))">▶</button>
        <button :disabled="!ready" @click="surfaceRef?.scrollToPage(Math.max(0, totalPages - 1))">⏭</button>
      </div>

      <span class="sep" />

      <label class="ctrl">
        <input v-model="fitWidth" data-testid="docx-surface-fit-width" type="checkbox" />
        自适应
      </label>

      <span class="sep" />

      <div class="surface-find-wrap product-surface">
        <OfficeFindBar
          :query="searchQuery"
          :status="searchState.status"
          :active-index="searchState.activeIndex"
          :result-count="searchState.matches.length"
          :disabled="!ready"
          placeholder="搜索文档"
          @update:query="searchQuery = $event"
          @previous="void surfaceRef?.searchPrevious()"
          @next="void surfaceRef?.searchNext()"
          @close="closeSearch"
        />
      </div>
    </div>

    <p v-if="error" class="error" data-testid="docx-surface-error">{{ error }}</p>

    <div class="surface-container" data-testid="docx-surface-container">
      <DocxDocumentSurface
        v-if="model"
        ref="surfaceRef"
        :key="surfaceKey"
        :model="model"
        :show-tracked-changes="showTrackedChanges"
        :show-comments="showComments"
        :theme="isDark ? 'dark' : 'light'"
        :zoom="fitWidth ? undefined : zoom"
        :fit-width="fitWidth"
        document-id="demo-docx-document"
        :selection-mode="selectionMode"
        :emit-reference-candidates="selectionMode === 'object'"
        style="--docx-surface-bg: transparent; height: 72vh;"
        @page-count-change="onPageCountChange"
        @visible-page-range="onVisiblePageRange"
        @context-menu="onContextMenu"
        @selection-change="onSelectionChange"
        @search-state-change="searchState = $event"
        @update:zoom="zoom = $event"
        @reference-confirm="onReferenceConfirm"
        @reference-resolve="resolveEvent = $event"
        @reference-error="referenceError = $event.message"
        @region-draft-change="onRegionDraftChange"
      />
      <div v-else class="empty" data-testid="docx-surface-empty">
        <p>选择示例文档以查看最小嵌入组件的渲染效果。</p>
      </div>
    </div>

    <section class="reference-panel" data-testid="docx-reference-panel">
      <div class="reference-panel__header">
        <div>
          <strong>Agent 引用事件</strong>
          <p>Surface 只发送精确引用；如何展示、拼装提示词或调用 Agent 由宿主决定。</p>
        </div>
        <button :disabled="!latestReference" data-testid="docx-reference-resolve" @click="resolveLatestReference">重新定位</button>
        <button :disabled="!latestReference" data-testid="docx-reference-simulate-update" @click="simulateDocumentUpdate">模拟文件更新并解析</button>
      </div>
      <p v-if="referenceError" class="error">{{ referenceError }}</p>
      <div class="reference-panel__json">
        <div><span>referenceConfirm</span><pre>{{ referenceJson }}</pre></div>
        <div><span>referenceResolve</span><pre>{{ resolveJson }}</pre></div>
      </div>
    </section>

    <section class="capture-panel" data-testid="docx-region-capture-panel">
      <div class="capture-panel__header">
        <div>
          <strong>区域截图与标注</strong>
          <p>选择“区域”后在页面上拖出区域，再点击截图。位图显示在此处，标注文档以 JSON 往返。</p>
        </div>
        <label class="ctrl">
          截图倍率
          <select v-model.number="captureScale" data-testid="docx-region-capture-scale">
            <option :value="1">1x</option>
            <option :value="2">2x</option>
          </select>
        </label>
        <button
          :disabled="!pendingRegion || capturing"
          data-testid="docx-region-capture"
          @click="captureSelectedRegion"
        >{{ capturing ? "截图中…" : "截图并使用标注编辑器" }}</button>
        <button v-if="capture" data-testid="docx-region-capture-clear" @click="clearCapture">清除截图</button>
      </div>
      <p v-if="captureError" class="error" data-testid="docx-region-capture-error">{{ captureError }}</p>
      <p v-else-if="!pendingRegion" class="capture-panel__hint" data-testid="docx-region-capture-hint">
        尚未选择区域。切换到“区域”选择模式，在页面上拖动以创建区域。
      </p>
      <div v-else-if="capture" class="capture-panel__body" data-testid="docx-region-capture-output">
        <OfficeRegionAnnotator
          v-model="annotationDocument"
          :image="capture.url"
          :width="capture.width"
          :height="capture.height"
        />
        <div class="capture-panel__side">
          <strong>标注 JSON</strong>
          <pre data-testid="docx-region-annotation-json">{{ annotationJson }}</pre>
          <strong>source</strong>
          <pre data-testid="docx-region-capture-source">{{ captureSourceJson }}</pre>
        </div>
      </div>
    </section>

    <div class="status-grid" data-testid="docx-surface-status">
      <div data-testid="page-status" :data-state="pageState"><strong>状态：</strong>{{ pageState }}</div>
      <div data-testid="loaded-file"><strong>文件：</strong>{{ displayName || "未打开" }}</div>
      <div><strong>页数：</strong>{{ totalPages }}</div>
      <div><strong>当前页：</strong>{{ currentPage + 1 }}</div>
      <div><strong>选中：</strong>{{ selectionInfo }}</div>
      <div><strong>右键：</strong>{{ contextMenuInfo }}</div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from "vue"
import {
  bundledDocxWasmUrl,
  createDocxRuntime,
  type DocModel,
  type DocxImportResult,
} from "@arcships/docx-core"
import {
  DocxDocumentSurface,
  type DocxSearchState,
  type OfficeObjectReference,
  type OfficeReferenceConfirmEvent,
  type OfficeReferenceResolveEvent,
  type OfficeRegionDraftChange,
  type OfficeSelectionMode,
} from "@arcships/vue-docx"
import {
  OfficeFindBar,
  OfficeRegionAnnotator,
  captureRegion,
  createOfficeRegionAnnotationDocument,
  releaseRegionCapture,
  stringifyOfficeRegionAnnotationDocument,
  type OfficeRegionAnnotationDocument,
  type OfficeRegionCapture,
  type OfficeRegionCaptureRegion,
} from "@arcships/vue-ui"
import { createLatestRequestGate } from "../lib/latest-request"
import { readDemoTheme } from "../lib/demo-visual-settings"

// ── Samples ──────────────────────────────────────────────────────────
const samples = [
  { file: "demo.docx", label: "Demo — master services agreement" },
  { file: "legal-contract.docx", label: "Legal contract — multi-page" },
  { file: "invoice-table.docx", label: "Invoice table — merged cells and totals" },
  { file: "report-with-image.docx", label: "Report with image and rich text" },
  { file: "chinese-mixed.docx", label: "Chinese + English mixed text" },
  { file: "review-comments.docx", label: "Review — 修订、批注、脚注、尾注与搜索" },
  { file: "review-threads.docx", label: "Review threads — 批注线程、跨段范围、表格修订" },
  { file: "table-structures.docx", label: "Table structures — vMerge、嵌套表、重复表头" },
  { file: "sections-columns.docx", label: "Sections — 纵横混排、分栏、文本框、水印" },
  { file: "page-sizes.docx", label: "Page sizes — A4、A4 横向与 Letter 混排" },
]

// ── State ────────────────────────────────────────────────────────────
const selectedSample = ref(samples[0].file)
const model = shallowRef<DocModel | null>(null)
const displayName = ref("")
const sourceKind = ref("pending")
const error = ref<string | null>(null)
const ready = ref(false)
const loadCounter = ref(0)
const pageState = computed(() =>
  error.value ? "error" : ready.value ? "ready" : displayName.value ? "loading" : "idle",
)
const loadGate = createLatestRequestGate()

const showTrackedChanges = ref(true)
const showComments = ref(true)
const isDark = readDemoTheme() === "dark"
const zoom = ref(1)
const fitWidth = ref(false)
const searchQuery = ref("")

const totalPages = ref(0)
const currentPage = ref(0)
const searchState = shallowRef<DocxSearchState>({
  status: "idle",
  query: "",
  matches: [],
  activeIndex: -1,
})
const selectionInfo = ref("—")
const contextMenuInfo = ref("—")
const selectionMode = ref<OfficeSelectionMode>("content")
const latestReference = shallowRef<OfficeObjectReference | null>(null)
const confirmEvent = shallowRef<OfficeReferenceConfirmEvent | null>(null)
const resolveEvent = shallowRef<OfficeReferenceResolveEvent | null>(null)
const referenceError = ref("")
const referenceJson = computed(() => confirmEvent.value ? JSON.stringify(confirmEvent.value, null, 2) : "选择文字、页面或区域后，这里会显示可直接交给 Agent 的引用。")
const resolveJson = computed(() => resolveEvent.value ? JSON.stringify(resolveEvent.value, null, 2) : "尚未重新解析。")

// ── Region capture + annotation ──────────────────────────────────────
const pendingRegion = shallowRef<OfficeRegionCaptureRegion | null>(null)
const captureScale = ref(2)
const capturing = ref(false)
const captureError = ref("")
const capture = shallowRef<OfficeRegionCapture | null>(null)
const annotationDocument = shallowRef<OfficeRegionAnnotationDocument>(createOfficeRegionAnnotationDocument())
const annotationJson = computed(() => stringifyOfficeRegionAnnotationDocument(annotationDocument.value))
const captureSourceJson = computed(() => capture.value ? JSON.stringify(capture.value.source, null, 2) : "")

const surfaceRef = ref<InstanceType<typeof DocxDocumentSurface>>()
const surfaceKey = computed(() => `${displayName.value}-${loadCounter.value}`)

watch(
  [searchQuery, surfaceKey],
  async ([query], _previous, onCleanup) => {
    let current = true
    onCleanup(() => { current = false })
    await nextTick()
    if (!current) return
    const surface = surfaceRef.value
    if (!surface) return
    if (!query.trim()) {
      surface.clearSearch()
      return
    }
    void surface.search(query).catch((cause: unknown) => {
      if (!(cause instanceof Error) || cause.name !== "AbortError") {
        error.value = `Search failed: ${String(cause)}`
      }
    })
  },
  { flush: "post" },
)

// ── Runtime ──────────────────────────────────────────────────────────
const runtime = shallowRef(createDocxRuntime({
  wasmUrl: bundledDocxWasmUrl,
}))

// ── Actions ──────────────────────────────────────────────────────────
async function loadSelectedSample(): Promise<void> {
  // Latest wins: a slow sample that resolves after a newer one must not
  // overwrite the model, and unmount aborts whatever is still in flight.
  const request = loadGate.begin()
  const fileName = selectedSample.value
  const loader = runtime.value.createLoader()
  request.signal.addEventListener("abort", () => loader.cancel(), { once: true })
  clearCapture()
  error.value = null
  ready.value = false
  totalPages.value = 0
  currentPage.value = 0
  try {
    const response = await fetch(`/samples/${encodeURIComponent(fileName)}`, {
      signal: request.signal,
    })
    if (!request.isCurrent()) return
    if (!response.ok) {
      error.value = `Sample not found: ${fileName}`
      return
    }
    const buffer = await response.arrayBuffer()
    if (!request.isCurrent()) return
    const result = await loader.load(buffer, { transferBuffer: false })
    if (!request.isCurrent()) return
    model.value = result.model
    displayName.value = fileName
    sourceKind.value = result.source
    loadCounter.value++
  } catch (cause) {
    if (!request.isCurrent() || request.signal.aborted) return
    error.value = `Failed to load: ${String(cause)}`
  } finally {
    loader.dispose()
  }
}

function zoomDown(): void { zoom.value = Math.max(0.5, zoom.value - 0.25) }
function zoomUp(): void { zoom.value = Math.min(2, zoom.value + 0.25) }
function closeSearch(): void {
  searchQuery.value = ""
  surfaceRef.value?.clearSearch()
}

// ── Surface events ───────────────────────────────────────────────────
function onPageCountChange(count: number): void {
  totalPages.value = Math.max(0, count)
  ready.value = true
}

function onVisiblePageRange(range: { startPageIndex: number; endPageIndex: number }): void {
  if (range.endPageIndex >= range.startPageIndex) {
    currentPage.value = range.startPageIndex
  }
}

function onContextMenu(ctx: { pageIndex: number; clientX: number; clientY: number }): void {
  contextMenuInfo.value = `第 ${ctx.pageIndex + 1} 页 (${ctx.clientX}, ${ctx.clientY})`
}

function onSelectionChange(sel: { kind: string; text?: string; nodeIndex?: number; pageIndex?: number }): void {
  if (sel.kind === "none") selectionInfo.value = "—"
  else if (sel.text) selectionInfo.value = `"${sel.text.slice(0, 30)}"${sel.pageIndex != null ? ` 第${sel.pageIndex + 1}页` : ""}`
  else selectionInfo.value = sel.kind
}

function onReferenceConfirm(event: OfficeReferenceConfirmEvent): void {
  confirmEvent.value = event
  latestReference.value = event.reference
  resolveEvent.value = null
  referenceError.value = ""
  const locator = event.reference.locator
  if (locator.type === "manual-region" && locator.value.space === "page") {
    pendingRegion.value = locator.value
  }
}

function onRegionDraftChange(event: OfficeRegionDraftChange): void {
  if (event.phase === "change") pendingRegion.value = event.region
}

function clearCapture(): void {
  releaseRegionCapture(capture.value)
  capture.value = null
  pendingRegion.value = null
  annotationDocument.value = createOfficeRegionAnnotationDocument()
  captureError.value = ""
}

async function captureSelectedRegion(): Promise<void> {
  const region = pendingRegion.value
  const surface = surfaceRef.value
  if (!region || !("space" in region) || region.space !== "page") {
    captureError.value = "请先在“区域”模式下拖出一个页面区域。"
    return
  }
  if (!surface) return
  capturing.value = true
  captureError.value = ""
  try {
    const next = await captureRegion({
      surface,
      region: region.rect,
      target: { pageIndex: region.pageIndex },
      scale: captureScale.value,
    })
    releaseRegionCapture(capture.value)
    capture.value = next
    annotationDocument.value = createOfficeRegionAnnotationDocument({ source: next.source })
  } catch (cause) {
    captureError.value = cause instanceof Error ? cause.message : String(cause)
  } finally {
    capturing.value = false
  }
}

async function resolveLatestReference(): Promise<void> {
  const reference = latestReference.value
  if (!reference || !surfaceRef.value) return
  referenceError.value = ""
  try { await surfaceRef.value.resolveReference(reference) }
  catch (cause) { referenceError.value = cause instanceof Error ? cause.message : String(cause) }
}

async function simulateDocumentUpdate(): Promise<void> {
  const reference = latestReference.value
  if (!reference) return
  await loadSelectedSample()
  if (!model.value) return
  // Simulate a real content update instead of only remounting the same bytes;
  // stable content now keeps the same revision and would not require reselection.
  const updated = model.value
  model.value = {
    ...updated,
    nodes: [
      ...updated.nodes,
      { type: "paragraph", children: [{ type: "text", text: `Simulated update ${new Date().toISOString()}` }] },
    ],
    metadata: { ...updated.metadata },
  }
  await nextTick()
  await nextTick()
  if (!surfaceRef.value) return
  try { await surfaceRef.value.resolveReference(reference) }
  catch (cause) { referenceError.value = cause instanceof Error ? cause.message : String(cause) }
}

// ── Teardown ─────────────────────────────────────────────────────────
onBeforeUnmount(() => {
  loadGate.abort()
  releaseRegionCapture(capture.value)
  runtime.value.dispose()
})

void loadSelectedSample()
</script>

<style scoped>
.page { padding: 16px; max-width: 1440px; margin: 0 auto; width: 100%; min-width: 0; }
h1 { margin-bottom: 4px; font-size: 1.5em; }
.desc { color: var(--muted-foreground); margin-bottom: 0; font-size: 13px; line-height: 1.5; }

/* Host-owned toolbar — not part of the surface component */
.toolbar-zone {
  display: flex; align-items: center; gap: 8px; flex-wrap: wrap;
  padding: 10px 12px; margin: 12px 0;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--background);
}
.ctrl { display: flex; align-items: center; gap: 4px; font-size: 13px; white-space: nowrap; min-width: 0; max-width: 100%; }
.ctrl input[type="text"] { width: 120px; max-width: 100%; min-width: 0; padding: 4px 8px; border: 1px solid var(--border); border-radius: 4px; }
.ctrl select { padding: 4px 8px; border: 1px solid var(--border); border-radius: 4px; max-width: 100%; min-width: 0; }
.surface-find-wrap { max-width: 100%; min-width: 0; }
.sep { width: 1px; height: 20px; background: var(--border); }
@media (max-width: 640px) {
  .toolbar-zone { padding: 8px; gap: 6px; }
  .ctrl { flex-wrap: wrap; white-space: normal; }
  .ctrl select { flex: 1 1 140px; width: 100%; }
  .surface-find-wrap { width: 100%; }
  .sep { display: none; }
}
.toolbar-zone button {
  padding: 4px 10px; border: 1px solid var(--border); border-radius: 4px;
  background: var(--background); cursor: pointer; font-size: 13px;
}
.toolbar-zone button:disabled { opacity: .4; cursor: default; }
.zoom-group, .page-group { gap: 2px; }
.zoom-value, .page-value { min-width: 40px; text-align: center; font-variant-numeric: tabular-nums; }

/* Surface container — hosts the embedded component */
.surface-container {
  border: 1px solid var(--border);
  margin-bottom: 12px;
  /* deliberately NO border-radius — surface should have no decorative chrome */
}

.error { color: #ef4444; font-size: 13px; margin-bottom: 8px; }
.empty { display: flex; align-items: center; justify-content: center; height: 240px; color: var(--muted-foreground); }

.status-grid {
  display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 8px;
  padding: 12px; border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--muted); font-size: 13px;
}

.reference-panel { margin: 12px 0; padding: 14px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--background); }
.reference-panel__header { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
.reference-panel__header > div { flex: 1 1 360px; }
.reference-panel__header p { color: var(--muted-foreground); font-size: 12px; margin: 4px 0 0; }
.reference-panel__header button { padding: 6px 10px; border: 1px solid var(--border); border-radius: 4px; background: var(--background); }
.reference-panel__json { display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 10px; margin-top: 12px; }
.reference-panel__json span { color: var(--muted-foreground); font-size: 12px; }
.reference-panel pre { background: #111827; color: #dbeafe; min-height: 150px; max-height: 360px; overflow: auto; padding: 10px; font: 11px/1.5 ui-monospace, monospace; white-space: pre-wrap; }

.capture-panel { margin: 12px 0; padding: 14px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--background); }
.capture-panel__header { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
.capture-panel__header > div { flex: 1 1 360px; }
.capture-panel__header p { color: var(--muted-foreground); font-size: 12px; margin: 4px 0 0; }
.capture-panel__header button { padding: 6px 10px; border: 1px solid var(--border); border-radius: 4px; background: var(--background); }
.capture-panel__header button:disabled { opacity: .45; cursor: default; }
.capture-panel__hint { color: var(--muted-foreground); font-size: 12px; margin: 10px 0 0; }
.capture-panel__body { display: grid; grid-template-columns: minmax(0, 1.4fr) minmax(280px, 1fr); gap: 12px; margin-top: 12px; align-items: start; }
.capture-panel__side { display: flex; flex-direction: column; gap: 6px; min-width: 0; }
.capture-panel__side strong { font-size: 12px; }
.capture-panel__side pre { background: #111827; color: #dbeafe; min-height: 120px; max-height: 260px; overflow: auto; padding: 10px; font: 11px/1.5 ui-monospace, monospace; white-space: pre-wrap; margin: 0; }
@media (max-width: 900px) { .capture-panel__body { grid-template-columns: 1fr; } }
</style>
