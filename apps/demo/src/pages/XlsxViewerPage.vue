<template>
  <div class="page xlsx-demo-page" :class="{ 'xlsx-demo-page--editor': editor }" data-testid="xlsx-viewer-page">
    <header class="demo-bar" aria-label="XLSX controls">
      <div class="demo-bar__title">
        <h1>{{ editor ? "XLSX Editor" : "XLSX Viewer" }}</h1>
        <span class="demo-pill" :title="controller?.displayFileName || displayName || selectedSample">
          {{ controller?.displayFileName || displayName || selectedSample }}
        </span>
      </div>
      <div class="demo-bar__actions">
        <label class="demo-field-inline">
          <span>示例</span>
          <select v-model="selectedSample" data-testid="xlsx-sample-select" @change="loadSelectedSample">
            <option v-for="sample in samples" :key="sample.file" :value="sample.file">{{ sample.label }}</option>
          </select>
        </label>
        <button data-testid="xlsx-load-sample" type="button" @click="loadSelectedSample">加载示例</button>
        <label class="demo-field-inline"><input v-model="readOnly" data-testid="xlsx-read-only" type="checkbox" /> 只读</label>
      </div>
    </header>
    <input ref="fileInputRef" class="visually-hidden" data-testid="xlsx-file-input" type="file" aria-label="上传 Excel 或 CSV 文件" accept=".xlsx,.xls,.xlsb,.xlsm,.xltx,.xltm,.csv,text/csv" @change="onFileChange" />

    <div v-if="pageError" class="error" data-testid="load-error" :data-error-code="pageError.code">
      {{ pageError.code }}: {{ pageError.message }}
    </div>

    <div
      class="viewer-container product-surface product-region"
      :class="{ 'viewer-container--drag-active': isDragActive }"
      @dragenter.prevent="onDragEnter"
      @dragover.prevent="onDragOver"
      @dragleave.prevent="onDragLeave"
      @drop.prevent="onDrop"
    >
      <div v-if="isDragActive" class="drag-overlay"><span>放下 Excel 或 CSV 文件</span></div>
      <XlsxViewerWrapper
        v-if="viewerKey"
        :key="viewerKey"
        :file="fileBuffer ?? undefined"
        :src="src ?? undefined"
        :file-name="displayName || 'verification.xlsx'"
        :read-only="readOnly"
        :is-dark="isDark"
        :use-worker="useWorker"
        :editor="editor"
        :url-policy="urlPolicy"
        :defer-loading-above-bytes="deferLoadingAboveBytes"
        @controller-ready="onControllerReady"
        @diagnostic="onDiagnostic"
        @upload="openFilePicker"
        @file-drop="onViewerFileDrop"
        @update:read-only="onReadOnlyChange"
        @toggle-theme="isDark = !isDark"
      />
      <div v-else class="empty"><p>请选择工作簿、拖入本地文件或输入地址。</p></div>
    </div>

    <div class="status-grid info-grid verification-section">
      <div><strong>状态：</strong><span data-testid="page-status" :data-state="pageState">{{ pageState }}</span></div>
      <div><strong>文件：</strong><span data-testid="loaded-file">{{ controller?.displayFileName || displayName || "未打开" }}</span></div>
      <div><strong>来源：</strong>{{ sourceKind }}</div>
      <div><strong>模式：</strong>{{ readOnly ? "只读" : "可编辑" }}</div>
      <div><strong>请求 Worker：</strong><span data-testid="xlsx-worker-requested" :data-worker-requested="String(useWorker)">{{ useWorker ? "开启" : "关闭" }}</span></div>
      <div><strong>实际执行：</strong><span data-testid="xlsx-worker-actual" :data-worker-backed="String(Boolean(controller?.isWorkerBacked))">{{ actualWorkerMode }}</span></div>
      <div v-if="workerModeNote" class="worker-note" data-testid="xlsx-worker-note">{{ workerModeNote }}</div>
      <div data-testid="xlsx-hyperlink-count"><strong>超链接：</strong>{{ controller?.activeSheet?.hyperlinks.length ?? 0 }}</div>
      <div data-testid="xlsx-comment-count"><strong>批注：</strong>{{ controller?.activeSheet?.comments.length ?? 0 }}</div>
      <div data-testid="xlsx-conditional-format-count"><strong>条件格式：</strong>{{ controller?.activeSheet?.conditionalFormatRules.length ?? 0 }}</div>
      <div data-testid="xlsx-sparkline-count"><strong>迷你图：</strong>{{ controller?.activeSheet?.sparklines.length ?? 0 }}</div>
      <div data-testid="xlsx-shape-count"><strong>形状：</strong>{{ controller?.shapes.length ?? 0 }}</div>
      <div data-testid="xlsx-form-control-count"><strong>控件：</strong>{{ controller?.formControls.length ?? 0 }}</div>
      <div
        data-testid="xlsx-page-setup-status"
        :data-orientation="controller?.activeSheet?.pageSetup.orientation"
        :data-paper-size="controller?.activeSheet?.pageSetup.paperSize"
      ><strong>页面设置：</strong>{{ pageSetupSummary }}</div>
    </div>

    <details class="runtime-details" data-testid="xlsx-runtime-details">
      <summary>地址规则与运行诊断</summary>
      <div class="policy-panel" data-testid="xlsx-runtime-config">
        <label class="checkbox-label"><input v-model="useWorker" data-testid="xlsx-use-worker" type="checkbox" />使用 Worker</label>
        <label>XLSX 地址 <input v-model="remoteUrl" data-testid="xlsx-url-input" inputmode="url" @keydown.enter="loadUrl" /></label>
        <label>baseUrl <input v-model="baseUrl" data-testid="xlsx-policy-base-url" inputmode="url" /></label>
        <label>允许协议 <input v-model="allowedProtocolsText" data-testid="xlsx-allowed-protocols" /></label>
        <label>允许来源 <input v-model="allowedOriginsText" data-testid="xlsx-allowed-origins" /></label>
        <label class="checkbox-label"><input v-model="allowHttpOnLocalhost" data-testid="xlsx-allow-localhost-http" type="checkbox" />允许 localhost 的 HTTP</label>
        <label>延迟解析阈值（字节）<input v-model.number="deferLoadingAboveBytes" data-testid="xlsx-defer-loading-above-bytes" min="0" type="number" /></label>
        <button data-testid="xlsx-apply-url" :disabled="!remoteUrl.trim()" @click="loadUrl">应用地址和规则</button>
        <button data-testid="xlsx-continue-deferred" :disabled="!controller?.canLoadDeferred" @click="continueDeferredLoad">继续解析</button>
        <button data-testid="xlsx-download-source" :disabled="!controller?.canDownload" @click="downloadSource">下载源文件</button>
      </div>
      <div class="diagnostics" data-testid="xlsx-diagnostics" aria-live="polite">
        <ol>
          <li v-for="entry in diagnostics" :key="entry.id" :data-diagnostic-type="entry.type">
            #{{ entry.requestId }} {{ entry.type }}<span v-if="entry.taskId"> · {{ entry.taskId }}</span><span v-if="entry.error?.code"> · {{ entry.error.code }}</span><span v-if="entry.bytes !== undefined"> · {{ entry.bytes }} bytes</span>
          </li>
        </ol>
      </div>
    </details>
  </div>
</template>

<script setup lang="ts">
import { computed, defineComponent, h, onBeforeUnmount, onMounted, ref, shallowRef, type PropType } from "vue"
import {
  isSupportedXlsxFileName,
  useXlsxViewerController,
  XlsxViewer,
  type XlsxDiagnostic,
  type XlsxLoadError,
  type XlsxUrlPolicy,
} from "@arcships/vue-xlsx"
import { resolvePaperSize, type XlsxViewerController } from "@arcships/xlsx-core"
import { readDemoTheme } from "../lib/demo-visual-settings"
import { readRouteCapture } from "../lib/route-capture"
import "@fontsource-variable/geist"

const props = withDefaults(defineProps<{ editor?: boolean }>(), { editor: false })
const routeCapture = readRouteCapture()

const XlsxViewerWrapper = defineComponent({
  props: {
    file: { type: Object as PropType<ArrayBuffer | undefined> },
    src: { type: String as PropType<string | undefined> },
    fileName: { type: String as PropType<string | undefined> },
    readOnly: { type: Boolean, default: false },
    isDark: { type: Boolean, default: false },
    useWorker: { type: Boolean, default: true },
    editor: { type: Boolean, default: false },
    deferLoadingAboveBytes: { type: Number, default: 0 },
    urlPolicy: { type: Object as PropType<XlsxUrlPolicy>, required: true },
  },
  emits: ["controller-ready", "diagnostic", "update:readOnly", "upload", "file-drop", "toggle-theme"],
  setup(props, { emit }) {
    const controller: XlsxViewerController = useXlsxViewerController({
      file: props.file,
      src: props.src,
      fileName: props.fileName,
      get readOnly() { return props.readOnly },
      useWorker: props.useWorker,
      deferLoadingAboveBytes: props.deferLoadingAboveBytes,
      urlPolicy: props.urlPolicy,
      onDiagnostic: (diagnostic) => emit("diagnostic", diagnostic),
    })
    onMounted(() => emit("controller-ready", controller))
    return () => h(XlsxViewer, {
      controller,
      readOnly: props.readOnly,
      isDark: props.isDark,
      rounded: false,
      chromeVariant: props.editor ? "editor" : "viewer",
      showDefaultToolbar: true,
      showRibbon: props.editor,
      showFormulaBar: props.editor,
      showStatusBar: props.editor || routeCapture.statusBar,
      enableSheetManagement: props.editor,
      showUpload: true,
      height: props.editor ? "100%" : "702px",
      onUpload: () => emit("upload"),
      onFileDrop: (file: File) => emit("file-drop", file),
      onToggleTheme: () => emit("toggle-theme"),
      "onUpdate:readOnly": (value: boolean) => emit("update:readOnly", value),
    })
  },
})

const samples = [
  { file: "financial-model.xlsx", label: "财务模型" },
  { file: "sales-table.xlsx", label: "销售表" },
  { file: "charts-images.xlsx", label: "完整展示：图表、图片、条件格式、迷你图、超链接、批注、形状与控件" },
  { file: "large-grid.xlsx", label: "大表格" },
  { file: "corrupted.xlsx", label: "损坏文件（失败用例）" },
]

const currentOrigin = globalThis.location.origin
const selectedSample = ref(samples[0].file)
const src = ref<string | null>(null)
const fileBuffer = ref<ArrayBuffer | null>(null)
const displayName = ref("")
const inputError = ref<XlsxLoadError | null>(null)
const controller = shallowRef<XlsxViewerController | null>(null)
const fileInputRef = ref<HTMLInputElement | null>(null)
const readOnly = ref(false)
// The workbook theme toggle in the editor app bar flips this, like the pinned
// reference's `onIsDarkChange`; the page chrome keeps the URL-driven theme.
const isDark = ref(readDemoTheme() === "dark")
const useWorker = ref(true)
const sourceKind = ref("未选择")
const loadCounter = ref(0)
const remoteUrl = ref(`/samples/${selectedSample.value}`)
const baseUrl = ref(globalThis.location.href)
const allowedProtocolsText = ref("https:")
const allowedOriginsText = ref(currentOrigin)
const allowHttpOnLocalhost = ref(true)
const deferLoadingAboveBytes = ref(0)
const isDragActive = ref(false)
const diagnostics = ref<Array<XlsxDiagnostic & { id: number }>>([])
let diagnosticId = 0
let dragDepth = 0
let fileReadSequence = 0
let activeFileReader: FileReader | null = null

function splitList(value: string): string[] {
  return value.split(",").map((item) => item.trim()).filter(Boolean)
}

const urlPolicy = computed<XlsxUrlPolicy>(() => ({
  baseUrl: baseUrl.value.trim(),
  allowRelativeUrl: true,
  allowedProtocols: splitList(allowedProtocolsText.value),
  allowedOrigins: splitList(allowedOriginsText.value),
  allowHttpOnLocalhost: allowHttpOnLocalhost.value,
}))

const viewerKey = computed(() => {
  if (!src.value && !fileBuffer.value) return ""
  // Only a source change remounts the wrapper: a dropped file loads through the
  // controller, and the page only mirrors its name and origin in the label.
  return `${loadCounter.value}-${useWorker.value}-${deferLoadingAboveBytes.value}`
})
const pageState = computed(() => {
  if (inputError.value) return "error"
  if (!viewerKey.value) return "idle"
  return controller.value?.sourceState ?? "loading"
})
const pageError = computed<XlsxLoadError | null>(() => inputError.value ?? controller.value?.sourceError ?? null)
const actualWorkerMode = computed(() => {
  const current = controller.value
  if (!current || current.sourceState === "idle") return "未初始化"
  if (current.sourceState === "loading") return "加载中"
  if (current.sourceState === "error") return "加载失败"
  return current.isWorkerBacked ? "Worker" : "主线程"
})
// The Worker is a read-only path: an editable load always parses on the main
// thread. Say so instead of showing "requested: on / actual: main thread" with
// no explanation.
const workerModeNote = computed(() => {
  if (!useWorker.value) return "Worker 已关闭：本次加载在主线程解析。"
  const current = controller.value
  if (!current || current.sourceState !== "ready" || current.isWorkerBacked) return ""
  return "Worker 只用于只读加载；当前为可编辑模式，解析在主线程执行。勾选“只读”后重新加载即可使用 Worker。"
})
/** Demo evidence for #171: the authored page setup the viewer would print. */
const pageSetupSummary = computed(() => {
  const sheet = controller.value?.activeSheet
  if (!sheet) return "未打开"
  const setup = sheet.pageSetup
  const paper = resolvePaperSize(setup.paperSize).name
  const orientation = setup.orientation === "landscape" ? "横向" : "纵向"
  const scaling = setup.fitToPage
    ? `缩放到 ${setup.fitToWidth}×${setup.fitToHeight} 页`
    : `缩放 ${setup.scale}%`
  const area = sheet.printAreas.length > 0 ? `打印区域 ${sheet.printAreas.length} 个` : "整表打印"
  return `${paper} ${orientation} · ${scaling} · ${area}`
})

function beginLoad(kind: string, name: string) {
  controller.value = null
  inputError.value = null
  sourceKind.value = kind
  displayName.value = name
}

function invalidateFileRead(): number {
  const requestId = ++fileReadSequence
  if (activeFileReader?.readyState === FileReader.LOADING) {
    activeFileReader.abort()
  }
  activeFileReader = null
  return requestId
}

function loadSelectedSample() {
  invalidateFileRead()
  const file = selectedSample.value
  remoteUrl.value = `/samples/${file}`
  beginLoad("示例地址", file)
  fileBuffer.value = null
  src.value = remoteUrl.value
  loadCounter.value++
}

function loadUrl() {
  invalidateFileRead()
  const url = remoteUrl.value.trim()
  if (!url) return
  beginLoad("地址", url.split(/[?#]/)[0]?.split("/").pop() || "未命名工作簿")
  fileBuffer.value = null
  src.value = url
  loadCounter.value++
}

function processFile(file: File) {
  const requestId = invalidateFileRead()
  if (!isSupportedXlsxFileName(file.name)) {
    inputError.value = { code: "INVALID_WORKBOOK", message: "请选择受支持的 Excel 或 CSV 文件。", sourceKind: "file" }
    return
  }
  beginLoad("本地文件", file.name)
  src.value = null
  fileBuffer.value = null
  const reader = new FileReader()
  activeFileReader = reader
  reader.onload = () => {
    if (requestId !== fileReadSequence || activeFileReader !== reader) return
    activeFileReader = null
    fileBuffer.value = reader.result as ArrayBuffer
    loadCounter.value++
  }
  reader.onerror = () => {
    if (requestId !== fileReadSequence || activeFileReader !== reader) return
    activeFileReader = null
    inputError.value = { code: "INVALID_WORKBOOK", message: "无法读取工作簿。", sourceKind: "file" }
  }
  reader.readAsArrayBuffer(file)
}

function onFileChange(event: Event) {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (file) processFile(file)
}

function openFilePicker() {
  fileInputRef.value?.click()
}

function onControllerReady(nextController: XlsxViewerController) {
  controller.value = nextController
}

// The dropped workbook is already loading through `controller.loadFile()`; the
// page only mirrors its name and origin so the status grid stays truthful and
// a later remount keeps the dropped bytes.
function onViewerFileDrop(file: File) {
  invalidateFileRead()
  inputError.value = null
  sourceKind.value = "拖放文件"
  displayName.value = file.name
  void file.arrayBuffer().then((buffer) => {
    src.value = null
    fileBuffer.value = buffer
  })
}

function onReadOnlyChange(value: boolean) {
  readOnly.value = value
}

function onDiagnostic(diagnostic: XlsxDiagnostic) {
  diagnostics.value = [...diagnostics.value.slice(-9), { ...diagnostic, id: ++diagnosticId }]
}

function downloadSource() {
  controller.value?.download()
}

function continueDeferredLoad() {
  controller.value?.continueDeferredLoad()
}

function onDragEnter() {
  dragDepth++
  isDragActive.value = true
}

function onDragOver(event: DragEvent) {
  if (event.dataTransfer) event.dataTransfer.dropEffect = "copy"
}

function onDragLeave() {
  dragDepth--
  if (dragDepth <= 0) {
    dragDepth = 0
    isDragActive.value = false
  }
}

function onDrop(event: DragEvent) {
  dragDepth = 0
  isDragActive.value = false
  const file = event.dataTransfer?.files?.[0]
  if (file) processFile(file)
}

onBeforeUnmount(() => {
  invalidateFileRead()
})

loadSelectedSample()
</script>

<style scoped>
.page { display: flex; flex: 1; flex-direction: column; gap: 4px; padding: 4px 12px 12px; max-width: 1440px; margin: 0 auto; width: 100%; min-width: 0; }
.demo-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 4px 10px; min-height: 32px; padding: 2px 10px; border: 0; border-bottom: 0.5px solid var(--border); border-radius: 0; background: transparent; }
.demo-bar__title { display: flex; align-items: center; gap: 6px; min-width: 0; }
h1 { margin: 0; font-size: 12px; font-weight: 600; letter-spacing: -0.01em; color: var(--muted-foreground); white-space: nowrap; }
.demo-pill { padding: 1px 7px; border-radius: 999px; background: var(--surface-subtle); border: 0.5px solid var(--border); color: var(--muted-foreground); font-size: 11px; max-width: 220px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.demo-bar__actions { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
.demo-bar__actions button { min-height: 24px; padding: 2px 8px; font-size: 11.5px; }
.demo-field-inline { display: inline-flex; align-items: center; gap: 4px; font-size: 11.5px; color: var(--muted-foreground); white-space: nowrap; cursor: pointer; }
.demo-field-inline select { max-width: 240px; min-height: 24px; padding: 1px 6px; font-size: 11.5px; }
.product-surface { box-shadow: var(--shadow-sm); }
.verification-section { margin-top: 2px; }
.runtime-details { border: 0.5px solid var(--border); border-radius: var(--radius-md); padding: 8px 12px; background: var(--surface-subtle); color: var(--muted-foreground); }
.runtime-details summary { cursor: pointer; font-size: 12px; font-weight: 600; color: var(--foreground); }
.policy-panel { display: flex; gap: 10px 12px; align-items: flex-end; flex-wrap: wrap; margin: 10px 0; padding: 10px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--background); }
.policy-panel label { display: flex; gap: 4px; align-items: flex-start; flex-direction: column; font-size: 12px; color: var(--muted-foreground); }
.policy-panel .checkbox-label { flex-direction: row; align-items: center; min-height: 30px; }
.policy-panel input:not([type="checkbox"]) { min-width: 180px; }
.error { margin: 0; padding: 6px 10px; border: 0.5px solid var(--destructive); border-radius: var(--radius-md); background: color-mix(in oklch, var(--destructive) 8%, var(--background)); color: color-mix(in oklch, var(--destructive) 78%, var(--foreground)); font-size: 12px; }
.status-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 6px 12px; padding: 8px 12px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--surface-subtle); font-size: 12px; color: var(--muted-foreground); }
.worker-note { grid-column: 1 / -1; color: #92400e; }
:global(:root[data-theme="dark"] .worker-note) { color: #fbbf24; }
.viewer-container {
  border: 0.5px solid var(--border);
  border-radius: var(--radius-lg);
  overflow: clip;
  background: transparent;
  position: relative;
  /* L2 route parity: the upstream docs preview card is 702px tall for the
   * viewer and 626px for the editor; the editor surface itself keeps its own
   * 640px height and is clipped by the card, exactly like the reference. */
  height: 704px;
  transition: border-color 0.2s, background 0.2s;
}

.xlsx-demo-page--editor .viewer-container { height: calc(100dvh - 88px); min-height: 620px; }

/* L2 route parity: the reference route inherits the docs host font (Geist).
 * The demo shell uses the system sans stack, so scope the same host font to the
 * product region instead of restyling every demo page. */
.viewer-container {
  font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
  --office-font-sans: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
  --office-font-mono: "Geist Mono Variable", ui-monospace, SFMono-Regular, Menlo, monospace;
  border-color: light-dark(
    color-mix(in oklab, black 8%, transparent),
    color-mix(in oklab, white 10%, transparent)
  );
}

.viewer-container :deep(.xlsx-viewer) { height: 702px; min-height: 0; }
.xlsx-demo-page--editor .viewer-container :deep(.xlsx-viewer) { height: 100%; min-height: 0; }
.viewer-container--drag-active { border-color: #3b82f6; border-width: 2px; background: rgba(59, 130, 246, 0.04); }
.drag-overlay { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; background: rgba(59, 130, 246, 0.08); z-index: 100; pointer-events: none; }
.drag-overlay span { color: #3b82f6; font-size: 16px; font-weight: 600; }
.empty { display: flex; align-items: center; justify-content: center; height: 240px; color: var(--muted-foreground); }
.diagnostics { margin-top: 12px; border-top: 0.5px solid var(--border); padding-top: 10px; font-size: 12px; }
.diagnostics ol { margin: 0; padding-left: 20px; }
.visually-hidden { position: fixed; inline-size: 1px; block-size: 1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
@media (max-width: 760px) {
  .page { padding: 6px 8px 10px; }
  .demo-field-inline select { max-width: 180px; }
}
</style>
