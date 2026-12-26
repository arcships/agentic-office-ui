<template>
  <div class="page" data-testid="pdf-viewer-page">
    <h1>📑 PDF Viewer — 真实渲染页</h1>
    <p class="desc">PDFium Worker 从已取得的文档字节渲染真实页面，支持缩略图、翻页、缩放、旋转、全文搜索和下载。</p>

    <div class="controls control-panel">
      <label>
        示例 PDF
        <select v-model="selectedSample" data-testid="pdf-sample-select" @change="loadSelectedSample">
          <option v-for="sample in samples" :key="sample.file" :value="sample.file">
            {{ sample.label }}
          </option>
        </select>
      </label>
      <button data-testid="pdf-load-sample" @click="loadSelectedSample">加载示例</button>
      <label>
        密码（加密 PDF）
        <input v-model="pdfPassword" data-testid="pdf-password" type="password" autocomplete="off" placeholder="arcships" />
      </label>
      <label>
        本地 PDF
        <input data-testid="pdf-file-input" type="file" accept=".pdf,application/pdf" @change="onFileChange" />
      </label>
    </div>

    <div class="policy-panel" data-testid="pdf-runtime-config">
      <h2>公开来源规则</h2>
      <label>
        PDF 地址
        <input v-model="urlDraft" data-testid="pdf-url-input" inputmode="url" />
      </label>
      <label>
        baseUrl
        <input v-model="baseUrl" data-testid="pdf-policy-base-url" inputmode="url" />
      </label>
      <label>
        允许协议（逗号分隔）
        <input v-model="allowedProtocolsText" data-testid="pdf-allowed-protocols" />
      </label>
      <label>
        允许来源（逗号分隔）
        <input v-model="allowedOriginsText" data-testid="pdf-allowed-origins" />
      </label>
      <label class="checkbox-label">
        <input v-model="allowHttpOnLocalhost" data-testid="pdf-allow-localhost-http" type="checkbox" />
        允许 localhost 的 HTTP
      </label>
      <label>
        maxFileSize（字节）
        <input
          v-model="maxFileSizeDraft"
          data-testid="pdf-max-file-size"
          type="number"
          min="1"
          step="1"
          inputmode="numeric"
        />
      </label>
      <button data-testid="pdf-apply-max-file-size" @click="applyMaxFileSize">应用文件上限</button>
      <button data-testid="pdf-apply-url" @click="applyUrl">应用地址和规则</button>
      <span
        data-testid="pdf-max-file-size-active"
        :data-bytes="maxFileSize"
      >当前上限：{{ formatFileSize(maxFileSize) }}</span>
      <span v-if="maxFileSizeInputError" class="error" data-testid="pdf-max-file-size-error">
        {{ maxFileSizeInputError }}
      </span>
    </div>

    <div class="status-grid info-grid">
      <div><strong>状态：</strong><span data-testid="page-status" :data-state="pageState">{{ pageState }}</span></div>
      <div><strong>已加载：</strong><span data-testid="loaded-file">{{ fileName || "无" }}</span></div>
      <div><strong>来源：</strong>{{ sourceKind }}</div>
      <div><strong>页面：</strong>{{ numPages || "等待加载" }}；当前 {{ activePage }}</div>
    </div>

    <div v-if="pageError" class="error" data-testid="pdf-page-load-error" :data-error-code="pageError.code">
      {{ pageError.code }}: {{ pageError.message }}
    </div>

    <div class="viewer-container product-surface" data-route-region="viewer" data-testid="pdf-viewer-region">
      <PdfViewer
        v-if="source"
        :source="source"
        :url-policy="urlPolicy"
        :max-file-size="maxFileSize"
        :password="pdfPassword.trim() || undefined"
        :default-zoom="defaultZoom"
        :is-dark="isDark"
        :locale="viewerLocale"
        :file-name="fileName || 'verification.pdf'"
        :show-status-bar="showStatusBar"
        class="pdf-viewer-region"
        @document-load-success="onLoadSuccess"
        @document-load-error="onLoadError"
        @active-page-change="activePage = $event"
        @diagnostic="onDiagnostic"
        @file-drop="onDropFile"
      />
      <div v-else class="empty">
        <p>请选择 PDF 文件或输入地址。</p>
      </div>
    </div>

    <div class="diagnostics" data-testid="pdf-diagnostics" aria-live="polite">
      <h2>公开诊断</h2>
      <ol>
        <li
          v-for="entry in diagnostics"
          :key="entry.id"
          data-testid="pdf-diagnostic"
          :data-diagnostic-type="entry.type"
          :data-request-id="entry.requestId"
          :data-task-id="entry.taskId"
          :data-runtime-id="entry.runtimeId"
          :data-error-code="entry.code"
        >
          <!-- Visible text uses the per-page sequence, not the runtime UUIDs:
               the 50% visual capture includes this list in the viewport, and
               request/task/runtime IDs are intentionally random per load. The
               data-* attributes keep the real IDs for E2E assertions. -->
          #{{ entry.id }} {{ entry.type }}<span v-if="entry.taskId"> · {{ taskLabel(entry.taskId, entry.id) }}</span><span v-if="entry.runtimeId"> · runtime</span><span v-if="entry.code"> · {{ entry.code }}</span><span v-if="entry.bytes !== undefined"> · {{ entry.bytes }} bytes</span>
        </li>
      </ol>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, ref, shallowRef, watch } from "vue"
import { useRoute } from "vue-router"
import { PdfViewer, type PdfDiagnostic, type PdfLoadError, type PdfSource, type PdfUrlPolicy } from "@arcships/vue-pdf"
import "@fontsource-variable/geist"
import { readDemoTheme } from "../lib/demo-visual-settings"
import { readRouteCapture } from "../lib/route-capture"

const samples = [
  { file: "sample.pdf", label: "文本 PDF" },
  { file: "scanned-invoice.pdf", label: "扫描发票" },
  { file: "rotated-pages.pdf", label: "旋转页面" },
  { file: "large-contract.pdf", label: "长合同（240 页）" },
  { file: "cjk-report.pdf", label: "中文文本 PDF" },
  { file: "encrypted.pdf", label: "加密 PDF（密码 arcships）" },
  { file: "corrupted.pdf", label: "损坏文件（失败用例）" },
]

const currentOrigin = globalThis.location.origin
const DEFAULT_MAX_FILE_SIZE = 50 * 1024 * 1024
// L2 route parity switches (`?sample=`, `?zoom=`, `?statusbar=on`) are inert
// unless the harness passes them; see docs/testing/ui-parity-routes.md. The
// status bar is opt-in because the upstream viewer has no such bar.
const routeCapture = readRouteCapture()
const defaultZoom = routeCapture.zoom ?? 1
const viewerLocale = routeCapture.locale ?? "zh-CN"
const showStatusBar = routeCapture.statusBar
const selectedSample = ref(
  routeCapture.sample && samples.some((sample) => sample.file === routeCapture.sample)
    ? routeCapture.sample
    : samples[0].file,
)
const source = shallowRef<PdfSource | undefined>()
const fileName = ref("")
const sourceKind = ref("未选择")
const urlDraft = ref(`/samples/${selectedSample.value}`)
const baseUrl = ref(globalThis.location.href)
const allowedProtocolsText = ref("https:")
const allowedOriginsText = ref(currentOrigin)
const allowHttpOnLocalhost = ref(true)
const maxFileSize = ref(DEFAULT_MAX_FILE_SIZE)
const maxFileSizeDraft = ref(String(DEFAULT_MAX_FILE_SIZE))
const maxFileSizeInputError = ref("")
const pdfPassword = ref("")
const pageState = ref<"idle" | "loading" | "ready" | "error">("idle")
const route = useRoute()
const isDark = ref(readDemoTheme() === "dark")
watch(() => route.fullPath, () => {
  isDark.value = readDemoTheme() === "dark"
})
const pageError = ref<PdfLoadError | null>(null)
const numPages = ref(0)
const activePage = ref(1)
const diagnostics = ref<Array<PdfDiagnostic & { id: number; code?: string }>>([])
let diagnosticId = 0

function splitList(value: string): string[] {
  return value
    .split(",")
    .map((item) => item.trim())
    .filter(Boolean)
}

const urlPolicy = computed<PdfUrlPolicy>(() => ({
  baseUrl: baseUrl.value.trim(),
  allowRelativeUrl: true,
  allowedProtocols: splitList(allowedProtocolsText.value),
  allowedOrigins: splitList(allowedOriginsText.value),
  allowHttpOnLocalhost: allowHttpOnLocalhost.value,
}))

/** Stable visible task label; full UUID stays in data-task-id for E2E. */
function taskLabel(taskId: string, id: number): string {
  const parts = taskId.split("-")
  const prefix = parts.length >= 2 ? `${parts[0]}-${parts[1]}-` : taskId
  return `${prefix}${id}`
}

function formatFileSize(bytes: number): string {
  return `${(bytes / (1024 * 1024)).toFixed(2)} MiB（${bytes} 字节）`
}

function applyMaxFileSize() {
  const next = Number(maxFileSizeDraft.value)
  if (!Number.isSafeInteger(next) || next <= 0) {
    maxFileSizeInputError.value = "文件上限必须是大于 0 的整数。"
    return
  }
  maxFileSizeInputError.value = ""
  maxFileSize.value = next
}

function resetLoadState(nextKind: string, nextFileName: string) {
  sourceKind.value = nextKind
  fileName.value = nextFileName
  pageError.value = null
  pageState.value = "loading"
  numPages.value = 0
  activePage.value = 1
}

function loadSelectedSample() {
  const file = selectedSample.value
  urlDraft.value = `/samples/${file}`
  resetLoadState("示例地址", file)
  source.value = { kind: "url", url: urlDraft.value }
}

function applyUrl() {
  const url = urlDraft.value.trim()
  resetLoadState("地址", url || "未命名 PDF")
  source.value = { kind: "url", url }
}

function onFileChange(event: Event) {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  resetLoadState("本地文件", file.name)
  source.value = { kind: "blob", blob: file, fileName: file.name }
}

// The viewer loads the dropped PDF itself; the page mirrors the label and
// resets the counters, then follows the load through its diagnostic events.
function onDropFile(file: File) {
  resetLoadState("拖放文件", file.name)
}

function onLoadSuccess(pages: number) {
  numPages.value = pages
  pageError.value = null
  pageState.value = "ready"
}

function onLoadError(error: PdfLoadError) {
  pageError.value = error
  pageState.value = "error"
}

function onDiagnostic(event: PdfDiagnostic) {
  diagnostics.value = [
    ...diagnostics.value.slice(-9),
    { ...event, id: ++diagnosticId, code: event.error?.code },
  ]
  if (event.type === "load-start") pageState.value = "loading"
  if (event.type === "load-success") pageState.value = "ready"
  if (event.type === "load-error") pageState.value = "error"
}

loadSelectedSample()
</script>

<style scoped>
.page { padding: 24px; max-width: 1200px; margin: 0 auto; width: 100%; min-width: 0; }
h1 { margin-bottom: 4px; font-size: 1.5em; }
.desc { color: var(--muted-foreground); margin-bottom: 16px; font-size: 14px; }
.controls, .policy-panel { display: flex; gap: 12px; align-items: end; flex-wrap: wrap; margin-bottom: 12px; }
.controls label, .policy-panel label { display: flex; flex-direction: column; gap: 6px; align-items: flex-start; font-size: 13px; color: var(--muted-foreground); }
.controls input, .controls select, .controls button, .policy-panel input, .policy-panel button { min-height: 36px; padding: 8px 12px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--background); }
.controls button, .policy-panel button { cursor: pointer; }
.policy-panel { align-items: end; padding: 12px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--muted); }
.policy-panel h2 { flex-basis: 100%; margin: 0; font-size: 14px; }
.policy-panel input:not([type="checkbox"]) { min-width: 180px; }
.policy-panel .checkbox-label { flex-direction: row; align-items: center; min-height: 36px; }
.policy-panel .checkbox-label input { min-height: auto; }
.error { color: #dc2626; font-size: 13px; margin: 0 0 12px; }
.status-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 8px; padding: 12px; margin-bottom: 16px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--muted); font-size: 13px; }
.viewer-container { border: 1px solid var(--border); border-radius: var(--radius); overflow: auto; margin-bottom: 24px; }
/* L2 route parity: the reference route inherits the docs host font (Geist).
 * The demo shell uses the system sans stack, so scope the same host font to the
 * product region instead of restyling every demo page. */
[data-testid="pdf-viewer-page"] .viewer-container {
  font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
  /* The product region is a fixed 560px viewer with its own scroll area, and
     the reference docs card clips with `overflow-hidden`; matching the clip
     mode keeps the rounded-corner antialiasing identical. */
  overflow: hidden;
  /* Match the reference docs preview card's border token (8% black / 6%
     white); the demo's oklch(0.922) border is one step darker and shows at the
     rounded corners. */
  border-color: light-dark(
    color-mix(in oklab, black 8%, transparent),
    color-mix(in oklab, white 6%, transparent)
  );
}
/* L2 route parity: the product region is pinned to the upstream docs preview
 * height (560px) instead of following the viewport (80vh). */
.viewer-container :deep(.pdf-viewer-region) { height: 560px; }
.empty { display: flex; align-items: center; justify-content: center; height: 200px; color: var(--muted-foreground); }
.diagnostics { margin-top: 24px; border-top: 1px solid var(--border); padding-top: 12px; font-size: 13px; }
.diagnostics h2 { margin: 0 0 8px; font-size: 1.17em; }
.diagnostics ol { margin: 0; padding-left: 20px; }
</style>
