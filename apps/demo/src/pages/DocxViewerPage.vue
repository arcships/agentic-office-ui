<template>
  <div class="page" data-testid="docx-viewer-page">
    <header class="demo-bar" aria-label="DOCX viewer controls">
      <div class="demo-bar__title">
        <h1>DOCX Viewer</h1>
        <span class="demo-pill" :title="displayName || selectedSample">{{ displayName || selectedSample }}</span>
      </div>
      <div class="demo-bar__actions">
        <label class="demo-field-inline">
          <span>示例</span>
          <select v-model="selectedSample" data-testid="docx-sample-select" @change="loadSelectedSample">
            <option v-for="sample in samples" :key="sample.file" :value="sample.file">
              {{ sample.label }}
            </option>
          </select>
        </label>
        <button data-testid="docx-load-sample" type="button" @click="loadSelectedSample">打开示例</button>
        <label class="checkbox-action">
          <input v-model="showTrackedChanges" data-testid="docx-demo-show-tracked-changes" type="checkbox" />
          显示修订
        </label>
        <label class="checkbox-action">
          <input v-model="showComments" data-testid="docx-demo-show-comments" type="checkbox" />
          显示批注
        </label>
        <label class="file-action">
          <span>打开本地文件</span>
          <input data-testid="docx-file-input" type="file" :accept="DOCX_FILE_ACCEPT" @change="onFileChange" />
        </label>
      </div>
    </header>

    <p v-if="error" class="error" data-testid="docx-page-error">
      {{ errorCode ? `${errorCode}: ` : "" }}{{ error }}
    </p>

    <div class="viewer-container product-surface">
      <DocxViewer
        v-if="fileBuffer"
        :key="viewerKey"
        :file="fileBuffer"
        :file-name="displayName"
        :runtime="runtime"
        :show-toolbar="showToolbar"
        :show-upload="showUpload"
        :show-download="showDownload"
        :default-thumbnails-open="defaultThumbnailsOpen"
        :default-zoom="defaultZoom"
        :view-mode="viewMode"
        v-model:is-dark="isDark"
        v-model:show-tracked-changes="showTrackedChanges"
        v-model:show-comments="showComments"
        :revision-display="revisionDisplayOverride"
        style="height: 100%;"
        @update:view-mode="viewMode = $event"
        @load-start="onViewerLoadStart"
        @load-success="onViewerLoadSuccess"
        @load-error="onViewerLoadError"
      />
      <div v-else class="empty">
        <p>选择示例或打开本地 Word / OpenDocument 文本文档、模板文件。</p>
      </div>
    </div>

    <div class="status-grid info-grid verification-section">
      <div data-testid="page-status" :data-state="pageState"><strong>状态：</strong>{{ pageState }}</div>
      <div data-testid="loaded-file"><strong>文件：</strong>{{ displayName || "未打开" }}</div>
      <div data-testid="docx-import-source"><strong>执行位置：</strong>{{ sourceKind }}</div>
    </div>

    <details class="demo-drawer">
      <summary>组件 Props</summary>
      <fieldset class="props-panel" data-testid="docx-props-panel">
        <label class="checkbox-label">
          <input v-model="showToolbar" data-testid="docx-prop-show-toolbar" type="checkbox" />
          showToolbar
        </label>
        <label class="checkbox-label">
          <input v-model="showUpload" data-testid="docx-prop-show-upload" type="checkbox" />
          showUpload
        </label>
        <label class="checkbox-label">
          <input v-model="showDownload" data-testid="docx-prop-show-download" type="checkbox" />
          showDownload
        </label>
        <label class="checkbox-label">
          <input v-model="defaultThumbnailsOpen" data-testid="docx-prop-default-thumbnails-open" type="checkbox" />
          defaultThumbnailsOpen
        </label>
        <label class="checkbox-label">
          <input v-model="isDark" data-testid="docx-prop-is-dark" type="checkbox" />
          isDark
        </label>
        <label class="select-label">
          defaultZoom
          <select v-model.number="defaultZoom" data-testid="docx-prop-default-zoom">
            <option v-for="zoom in zoomOptions" :key="zoom" :value="zoom">{{ zoom }}%</option>
          </select>
        </label>
        <label class="select-label">
          viewMode
          <select v-model="viewMode" data-testid="docx-prop-view-mode">
            <option value="continuous">continuous</option>
            <option value="single">single</option>
            <option value="spread">spread</option>
          </select>
        </label>
      </fieldset>
    </details>

    <details class="runtime-details" data-testid="docx-runtime-details">
      <summary data-testid="docx-runtime-summary">运行配置与诊断</summary>
      <fieldset class="runtime-config" data-testid="docx-runtime-config">
        <legend>DOCX 运行配置</legend>
        <label>
          WASM 地址
          <input data-testid="docx-wasm-url" v-model="wasmUrl" type="url" />
        </label>
        <label>
          Worker 地址（留空使用包内 Worker）
          <input data-testid="docx-worker-url" v-model="workerUrl" type="url" />
        </label>
        <label class="checkbox-label">
          <input data-testid="docx-allow-main-thread-fallback" v-model="allowMainThreadFallback" type="checkbox" />
          允许受字节上限约束的主线程回退
        </label>
        <label>
          主线程回退上限（字节）
          <input data-testid="docx-main-thread-fallback-max-bytes" v-model.number="mainThreadFallbackMaxBytes" min="0" type="number" />
        </label>
        <button data-testid="apply-docx-runtime" type="button" @click="applyRuntimeConfig">应用运行配置</button>
      </fieldset>
      <section class="source-graph" data-testid="docx-source-graph">
        <h2>源文档图：保留 vs 近似</h2>
        <p v-if="!sourceGraph" data-testid="docx-source-graph-empty" class="source-graph-empty">
          尚未收到源文档图。导入成功后，这里会列出部件字节范围和保留/近似特性。
        </p>
        <template v-else>
          <p data-testid="docx-source-graph-summary">
            {{ sourceGraph.parts.length }} 个 XML 部件，{{ sourceGraph.assets.length }} 个二进制资源；
            文档 ID <code>{{ sourceGraph.documentId.slice(0, 16) }}…</code>
          </p>
          <div class="source-graph-features">
            <div data-testid="docx-preserved-only-features" data-support="preserved_only">
              <h3>仅保留（preserved_only）</h3>
              <ul>
                <li v-for="feature in preservedOnlyFeatures" :key="`${feature.partName}:${feature.feature}`" :data-feature="feature.feature">
                  <code>{{ feature.feature }}</code> × {{ feature.occurrences }} — {{ feature.partName }}
                </li>
              </ul>
              <p v-if="preservedOnlyFeatures.length === 0">无</p>
            </div>
            <div data-testid="docx-approximate-features" data-support="approximate_rendering">
              <h3>近似渲染（approximate_rendering）</h3>
              <ul>
                <li v-for="feature in approximateFeatures" :key="`${feature.partName}:${feature.feature}`" :data-feature="feature.feature">
                  <code>{{ feature.feature }}</code> × {{ feature.occurrences }} — {{ feature.partName }}
                </li>
              </ul>
              <p v-if="approximateFeatures.length === 0">无</p>
            </div>
          </div>
          <details>
            <summary>部件与字节范围</summary>
            <ul data-testid="docx-source-parts">
              <li v-for="part in sourceGraph.parts" :key="part.name" :data-part="part.name">
                <code>{{ part.name }}</code> — {{ part.byteLength }} 字节
                <span v-if="part.error" class="source-graph-error">（{{ part.error }}）</span>
              </li>
            </ul>
          </details>
          <p v-if="sourceGraph.warnings.length" data-testid="docx-source-warnings">
            警告：{{ sourceGraph.warnings.join("；") }}
          </p>
        </template>
      </section>
      <pre data-testid="docx-diagnostics">{{ JSON.stringify(diagnostics, null, 2) }}</pre>
    </details>
  </div>
</template>

<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, watch } from "vue"
import { useRoute } from "vue-router"
import type { DocxRevisionDisplay } from "@arcships/docx-core"
import { readDemoTheme } from "../lib/demo-visual-settings"
import {
  bundledDocxWasmUrl,
  createDocxRuntime,
  type DocumentSourceGraph,
  type DocxImportDiagnostic,
  type DocxImportResult,
} from "@arcships/docx-core"
import {
  DOCX_FILE_ACCEPT,
  DocxViewer,
  isSupportedDocumentFileName,
} from "@arcships/vue-docx"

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
  { file: "corrupted.docx", label: "Corrupted DOCX — negative test" },
]

type PageState = "idle" | "loading" | "ready" | "error"
type PageLoadSource = "sample" | "file"
type PageLoadDiagnostic = {
  type: "page-load-start" | "page-load-success" | "page-load-error" | "page-load-cancelled"
  requestId: string
  source: PageLoadSource
  fileName: string
}
type VisibleDiagnostic = DocxImportDiagnostic | PageLoadDiagnostic

const selectedSample = ref(samples[0].file)
const fileBuffer = ref<ArrayBuffer | null>(null)
const error = ref<string | null>(null)
const errorCode = ref<string | null>(null)
const displayName = ref("")
const sourceKind = ref("pending")
const loadCounter = ref(0)
const pageState = ref<PageState>("idle")
const wasmUrl = ref(bundledDocxWasmUrl)
const workerUrl = ref("")
const allowMainThreadFallback = ref(false)
const mainThreadFallbackMaxBytes = ref(0)
const showTrackedChanges = ref(true)
const showComments = ref(true)

// Test hook: `?revisionDisplay=inline|balloons|none` pins the review display so a
// capture can measure one mode at a time. Without it the viewer keeps its own
// default (inline), which keeps insertions and deletions in the text flow.
const REVISION_DISPLAYS: readonly DocxRevisionDisplay[] = ["inline", "balloons", "none"]
const route = useRoute()
const revisionDisplayOverride = computed<DocxRevisionDisplay | null>(() => {
  const raw = route.query.revisionDisplay
  const value = Array.isArray(raw) ? raw[0] : raw
  return typeof value === "string" && (REVISION_DISPLAYS as readonly string[]).includes(value)
    ? (value as DocxRevisionDisplay)
    : null
})
const showToolbar = ref(true)
const showUpload = ref(true)
const showDownload = ref(true)
const defaultThumbnailsOpen = ref(false)
const isDark = ref(readDemoTheme() === "dark")
watch(() => route.fullPath, () => {
  isDark.value = readDemoTheme() === "dark"
})
const defaultZoom = ref(100)
const viewMode = ref<import("@arcships/vue-docx").DocxViewMode>("continuous")
const zoomOptions = [50, 75, 100, 125, 150, 175, 200]
const diagnostics = ref<VisibleDiagnostic[]>([])
const sourceGraph = shallowRef<DocumentSourceGraph | null>(null)
const preservedOnlyFeatures = computed(
  () => sourceGraph.value?.preservedFeatures.filter((feature) => feature.support === "preserved_only") ?? [],
)
const approximateFeatures = computed(
  () => sourceGraph.value?.preservedFeatures.filter((feature) => feature.support === "approximate_rendering") ?? [],
)
let pageLoadSequence = 0
let activePageLoad:
  | {
      id: number
      source: PageLoadSource
      fileName: string
      fetchController?: AbortController
      reader?: FileReader
    }
  | undefined

function recordDiagnostic(event: DocxImportDiagnostic): void {
  diagnostics.value = [...diagnostics.value, event].slice(-50)
}

function recordSourceGraph(graph: DocumentSourceGraph): void {
  sourceGraph.value = graph
}

function recordPageLoadDiagnostic(
  type: PageLoadDiagnostic["type"],
  request: NonNullable<typeof activePageLoad>,
): void {
  diagnostics.value = [
    ...diagnostics.value,
    {
      type,
      requestId: `page:${request.id}`,
      source: request.source,
      fileName: request.fileName,
    },
  ].slice(-50)
}

function abandonActivePageLoad(): void {
  const request = activePageLoad
  if (!request) return
  activePageLoad = undefined
  request.fetchController?.abort()
  if (request.reader?.readyState === FileReader.LOADING) {
    request.reader.abort()
  }
  recordPageLoadDiagnostic("page-load-cancelled", request)
}

function beginPageLoad(source: PageLoadSource, fileName: string) {
  abandonActivePageLoad()
  const request = {
    id: ++pageLoadSequence,
    source,
    fileName,
  }
  activePageLoad = request
  pageState.value = "loading"
  sourceGraph.value = null
  error.value = null
  errorCode.value = null
  recordPageLoadDiagnostic("page-load-start", request)
  return request
}

function isCurrentPageLoad(request: NonNullable<typeof activePageLoad>): boolean {
  return activePageLoad?.id === request.id
}

function createPageRuntime() {
  return createDocxRuntime({
    wasmUrl: wasmUrl.value.trim() || bundledDocxWasmUrl,
    workerUrl: workerUrl.value.trim() || undefined,
    allowMainThreadFallback: allowMainThreadFallback.value,
    mainThreadFallbackMaxBytes: Math.max(0, mainThreadFallbackMaxBytes.value || 0),
    onDiagnostic: recordDiagnostic,
    onSourceGraph: recordSourceGraph,
  })
}

const runtime = shallowRef(createPageRuntime())
const viewerKey = computed(() => `${displayName.value}-${loadCounter.value}-${String(defaultThumbnailsOpen.value)}`)

function setError(message: string, code: string, options?: { clearBuffer?: boolean }): void {
  if (options?.clearBuffer) {
    fileBuffer.value = null
    displayName.value = ""
    sourceKind.value = "pending"
    sourceGraph.value = null
  }
  error.value = message
  errorCode.value = code
  pageState.value = "error"
}

function setBuffer(buffer: ArrayBuffer, name: string): void {
  fileBuffer.value = buffer
  displayName.value = name
  sourceKind.value = "pending"
  error.value = null
  errorCode.value = null
  pageState.value = "loading"
  loadCounter.value++
}

function onFileChange(event: Event): void {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  const request = beginPageLoad("file", file.name)
  if (!isSupportedDocumentFileName(file.name)) {
    if (isCurrentPageLoad(request)) {
      activePageLoad = undefined
      setError("Please select a supported Word or OpenDocument text document", "PARSE_FAILED")
      recordPageLoadDiagnostic("page-load-error", request)
    }
    return
  }
  const reader = new FileReader()
  activePageLoad = { ...request, reader }
  reader.onload = () => {
    if (!isCurrentPageLoad(request)) return
    activePageLoad = undefined
    setBuffer(reader.result as ArrayBuffer, file.name)
    recordPageLoadDiagnostic("page-load-success", request)
  }
  reader.onerror = () => {
    if (!isCurrentPageLoad(request)) return
    activePageLoad = undefined
    setError("Failed to read file", "FETCH_FAILED")
    recordPageLoadDiagnostic("page-load-error", request)
  }
  reader.readAsArrayBuffer(file)
}

async function loadSelectedSample(): Promise<void> {
  const fileName = selectedSample.value
  const request = beginPageLoad("sample", fileName)
  const fetchController = new AbortController()
  activePageLoad = { ...request, fetchController }
  try {
    const response = await fetch(`/samples/${encodeURIComponent(fileName)}`, { signal: fetchController.signal })
    if (!isCurrentPageLoad(request)) return
    if (!response.ok) {
      activePageLoad = undefined
      const message = response.status === 404
        ? `Sample file not found: ${fileName}`
        : `Failed to load sample (${fileName}): HTTP ${response.status}${response.statusText ? ` ${response.statusText}` : ""}`
      setError(message, "FETCH_FAILED", { clearBuffer: true })
      recordPageLoadDiagnostic("page-load-error", request)
      return
    }
    const buffer = await response.arrayBuffer()
    if (!isCurrentPageLoad(request)) return
    activePageLoad = undefined
    setBuffer(buffer, fileName)
    recordPageLoadDiagnostic("page-load-success", request)
  } catch (cause) {
    if (!isCurrentPageLoad(request) || fetchController.signal.aborted) return
    activePageLoad = undefined
    setError(`Failed to load sample: ${String(cause)}`, "FETCH_FAILED", { clearBuffer: true })
    recordPageLoadDiagnostic("page-load-error", request)
  }
}

function applyRuntimeConfig(): void {
  abandonActivePageLoad()
  runtime.value.dispose()
  diagnostics.value = []
  runtime.value = createPageRuntime()
  void loadSelectedSample()
}

function onViewerLoadStart(): void {
  pageState.value = "loading"
}

function onViewerLoadSuccess(result: DocxImportResult): void {
  sourceKind.value = result.source
  error.value = null
  errorCode.value = null
  pageState.value = "ready"
}

function onViewerLoadError(cause: Error): void {
  const code = (cause as Error & { code?: unknown }).code
  setError(cause.message, typeof code === "string" ? code : "PARSE_FAILED")
}

onBeforeUnmount(() => {
  abandonActivePageLoad()
  runtime.value.dispose()
})

void loadSelectedSample()
</script>

<style scoped>
.page { display: flex; flex: 1; flex-direction: column; gap: 6px; padding: 6px 12px 12px; width: 100%; min-width: 0; }
.demo-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 6px 12px; padding: 4px 10px; border: 0.5px solid var(--border); border-radius: var(--radius-lg); background: var(--surface-subtle); }
.demo-bar__title { display: flex; align-items: center; gap: 6px; min-width: 0; }
h1 { margin: 0; font-size: 13px; font-weight: 650; letter-spacing: -0.01em; white-space: nowrap; }
.demo-pill { padding: 2px 8px; border-radius: 999px; background: var(--background); border: 0.5px solid var(--border); color: var(--muted-foreground); font-size: 11px; max-width: 220px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.demo-bar__actions { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
.demo-field-inline { display: inline-flex; align-items: center; gap: 5px; font-size: 12px; color: var(--muted-foreground); white-space: nowrap; }
.demo-field-inline select { max-width: 240px; }
.checkbox-action { display: inline-flex; align-items: center; gap: 5px; font-size: 12px; color: var(--muted-foreground); white-space: nowrap; cursor: pointer; }
.file-action {
  display: inline-flex; align-items: center; min-height: 28px; padding: 3px 10px;
  border: 0.5px solid var(--border); border-radius: var(--radius-md);
  background: var(--background); color: var(--foreground); font-size: 12px; font-weight: 500;
  cursor: pointer; box-shadow: var(--shadow-sm); white-space: nowrap;
}
.file-action:hover { background: var(--accent); }
.file-action input { display: none; }
.viewer-container { height: calc(100vh - 104px); min-height: 620px; border: 0.5px solid var(--border); border-radius: var(--radius-lg); overflow: hidden; box-shadow: var(--shadow-sm); }
.status-grid { display: flex; flex-wrap: wrap; gap: 6px 18px; padding: 6px 10px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--surface-subtle); font-size: 12px; color: var(--muted-foreground); }
.demo-drawer, .runtime-details { border: 0.5px solid var(--border); border-radius: var(--radius-md); padding: 8px 12px; background: var(--surface-subtle); color: var(--muted-foreground); }
.demo-drawer summary, .runtime-details summary { cursor: pointer; font-size: 12px; font-weight: 600; color: var(--foreground); }
.props-panel { display: flex; gap: 10px 16px; align-items: center; flex-wrap: wrap; padding: 10px 0 2px; border: 0; }
.props-panel .checkbox-label, .props-panel .select-label { display: inline-flex; flex-direction: row; align-items: center; gap: 6px; font-size: 12px; color: var(--foreground); white-space: nowrap; }
.runtime-config { display: flex; gap: 10px 12px; align-items: flex-end; flex-wrap: wrap; margin: 10px 0; padding: 10px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--background); }
.runtime-config legend { padding: 0 6px; font-size: 12px; color: var(--muted-foreground); }
.runtime-config label { display: flex; flex-direction: column; gap: 4px; align-items: flex-start; font-size: 12px; color: var(--muted-foreground); }
.runtime-config input[type="url"] { min-width: 260px; }
.runtime-config .checkbox-label { flex-direction: row; align-items: center; }
.source-graph { margin: 10px 0; padding: 10px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--background); font-size: 12px; color: var(--foreground); }
.source-graph h2 { margin: 0 0 6px; font-size: 12px; }
.source-graph h3 { margin: 0 0 4px; font-size: 12px; }
.source-graph ul { margin: 0; padding-left: 18px; }
.source-graph code { overflow-wrap: anywhere; }
.source-graph-empty { margin: 0; color: var(--muted-foreground); }
.source-graph-features { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 12px; margin: 8px 0; }
.source-graph-error { color: var(--destructive); }
.runtime-details pre { max-height: 260px; overflow: auto; padding: 10px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--background); white-space: pre-wrap; font-size: 11px; color: var(--foreground); }
.error { margin: 0; padding: 6px 10px; border: 0.5px solid var(--destructive); border-radius: var(--radius-md); background: color-mix(in oklch, var(--destructive) 8%, var(--background)); color: color-mix(in oklch, var(--destructive) 78%, var(--foreground)); font-size: 12px; }
.empty { display: flex; align-items: center; justify-content: center; height: 200px; color: var(--muted-foreground); }
@media (max-width: 760px) {
  .page { padding: 6px 8px 10px; }
  .viewer-container { height: 640px; min-height: 520px; }
  .demo-field-inline select { max-width: 180px; }
  .runtime-config input[type="url"] { min-width: min(260px, 76vw); }
}
</style>
