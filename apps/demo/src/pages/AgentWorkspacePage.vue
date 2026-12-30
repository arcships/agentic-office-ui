<template>
  <DemoStageShell
    title="Agent Workspace"
    icon="bot"
    :accent="activeFormat"
    :file-name="displayedFileName"
    file-name-test-id="workspace-active-file"
    page-test-id="agent-workspace-page"
    stage-class="product-surface"
    :bar-label="t('Agent 协作工作台控制栏', 'Agent workspace controls')"
  >
    <template #meta>
      <code class="ds-sr-only" data-testid="workspace-active-format">{{ activeFormatLabel }}</code>
      <span class="ds-sr-only" data-testid="workspace-status" role="status">{{ statusMessage }}</span>
    </template>

    <template #actions>
      <div class="aw-fmt-seg" role="tablist" :aria-label="t('文档格式', 'Document format')">
        <span class="aw-fmt-thumb" :style="fmtThumbStyle" aria-hidden="true" />
        <button
          v-for="(tab, idx) in formatTabs"
          :key="tab.id"
          :ref="(el) => setFmtBtnRef(el, idx)"
          type="button"
          role="tab"
          :aria-selected="activeFormat === tab.id"
          :class="['aw-fmt-btn', { 'is-active': activeFormat === tab.id }]"
          :data-testid="`workspace-tab-${tab.id}`"
          @click="switchFormat(tab.id)"
        >
          {{ tab.label }}
        </button>
      </div>

      <button
        v-if="activeFormat === 'ofd'"
        type="button"
        class="ds-btn aw-icon-action"
        :disabled="!ofdSource"
        :aria-label="t('导出 PDF', 'Export PDF')"
        :title="t('导出 PDF', 'Export PDF')"
        data-testid="workspace-export-ofd-pdf"
        @click="handleExportOfdAsPdf"
      >
        <OfficeIcon name="download" :size="14" />
      </button>

      <label
        class="ds-upload aw-icon-action"
        :aria-label="t('打开本地文件', 'Open local file')"
        :title="t('打开文件', 'Open file')"
      >
        <OfficeIcon name="upload" :size="14" />
        <input
          type="file"
          :accept="ALL_FORMATS_ACCEPT"
          :aria-label="t('打开本地文件', 'Open local file')"
          data-testid="workspace-file-input"
          @change="onLocalFileChange"
        />
      </label>

      <button
        type="button"
        class="ds-btn aw-icon-action aw-devtools-toggle"
        :class="{ 'is-open': bridgePanelOpen }"
        :aria-expanded="bridgePanelOpen"
        aria-controls="workspace-bridge-body"
        :aria-label="t('开发工具', 'DevTools')"
        :title="t('开发工具', 'DevTools')"
        data-testid="bridge-panel-toggle"
        @click="bridgePanelOpen = !bridgePanelOpen"
      >
        <OfficeIcon name="sliders" :size="14" />
      </button>
    </template>

    <template #alert>
      <div
        v-if="formatErrorBanner"
        class="ds-error aw-alert"
        role="alert"
        data-testid="workspace-format-error"
        :data-error-code="formatErrorBanner.code"
      >
        <strong>{{ formatErrorBanner.code }}:</strong>
        <span>{{ formatErrorBanner.message }}</span>
        <button
          type="button"
          class="ds-btn ds-btn--ghost ds-btn--xs aw-alert__close"
          :aria-label="t('关闭错误提示', 'Dismiss error')"
          @click="formatErrorBanner = null"
        >
          <OfficeIcon name="x" :size="12" />
        </button>
      </div>

      <div
        v-if="legacyBannerText && !formatLoadFailed"
        class="aw-alert aw-alert--legacy"
        role="status"
        data-testid="workspace-legacy-banner"
      >
        <span>{{ legacyBannerText }}</span>
      </div>
    </template>

    <div class="workspace__body">
      <section
        class="workspace__canvas"
        :aria-label="t('文档工作区画布', 'Document workspace canvas')"
        data-testid="workspace-canvas"
        @mouseup="onCanvasPointerSelection"
        @keyup="onCanvasPointerSelection"
      >
        <Transition name="aw-stage" mode="out-in">
          <div v-if="formatLoadFailed" key="error" class="workspace__canvas-error" role="alert" data-testid="workspace-canvas-error">
            <strong>{{ formatErrorBanner?.code ?? "LOAD_ERROR" }}</strong>
            <p>{{ formatErrorBanner?.message ?? statusMessage }}</p>
          </div>

          <div v-else-if="isLoadingDocument" key="loading" class="workspace__skeleton" data-testid="workspace-loading" aria-busy="true">
            <div class="aw-skel-sheet">
              <div class="aw-skel-line aw-skel-line--title" />
              <div class="aw-skel-line aw-skel-line--sub" />
              <div class="aw-skel-gap" />
              <div class="aw-skel-line" />
              <div class="aw-skel-line aw-skel-line--med" />
              <div class="aw-skel-line aw-skel-line--short" />
              <div class="aw-skel-gap" />
              <div class="aw-skel-block" />
            </div>
          </div>

          <DocxEditorViewer
            v-else-if="activeFormat === 'docx'"
            :key="`docx-${docxMountKey}`"
            :editor="docxEditor"
            :editable="true"
            revision-display="inline"
            :show-toolbar="true"
            :show-find="true"
            :show-comment-tools="true"
            :is-dark="isDark"
            style="height: 100%;"
          />

          <XlsxViewer
            v-else-if="activeFormat === 'xlsx' && xlsxController"
            :key="`xlsx-${xlsxMountKey}`"
            :controller="xlsxController"
            :agent-session="xlsxAgent"
            :is-dark="isDark"
            chrome-variant="editor"
            :show-default-toolbar="true"
            :show-ribbon="true"
            :show-formula-bar="true"
            :show-status-bar="true"
            height="100%"
          />

          <PptxEditor
            v-else-if="activeFormat === 'pptx'"
            ref="pptxEditorRef"
            :key="`pptx-${pptxMountKey}`"
            :source="pptxSource"
            :file-name="pptxFileName"
            :is-dark="isDark"
            :default-inspector-open="false"
            height="100%"
            :initial-zoom="pptxInitialZoom"
            @save="onPptxSave"
            @error="onChildError"
          />

          <PdfEditor
            v-else-if="activeFormat === 'pdf' && pdfSrc"
            ref="pdfEditorRef"
            :key="`pdf-${pdfMountKey}`"
            :src="pdfSrc"
            :url-policy="pdfUrlPolicy"
            :file-name="pdfFileName"
            default-zoom="fit-width"
            default-mode="annotate"
            annotation-author="Agent Workspace"
            :locale="isZh ? 'zh-CN' : 'en'"
            :is-dark="isDark"
            class="workspace__pdf-editor"
            @active-page-change="onPdfActivePageChange"
            @document-load-success="onPdfLoaded"
            @document-load-error="onPdfError"
          />

          <OfdEditor
            v-else-if="activeFormat === 'ofd' && ofdSource"
            ref="ofdEditorRef"
            :key="`ofd-${ofdMountKey}`"
            :source="ofdSource"
            :file-name="ofdFileName"
            :locale="isZh ? 'zh-CN' : 'en-US'"
            :is-dark="isDark"
            class="workspace__ofd-editor"
            @loaded="onOfdLoaded"
            @error="onChildError"
            @session-change="onOfdSessionChange"
          />

          <div v-else :key="`init-${activeFormat}`" class="workspace__skeleton" aria-busy="true">
            <div class="aw-skel-sheet">
              <div class="aw-skel-line aw-skel-line--title" />
              <div class="aw-skel-line aw-skel-line--med" />
            </div>
          </div>
        </Transition>
      </section>

      <!-- Single Morphing Agent Island (Idle · Running · Inline Review · Feedback) -->
      <AgentWorkspaceIsland
        v-if="!formatLoadFailed && !isLoadingDocument"
        v-model:apply-mode="applyMode"
        v-model:active-proposal-index="activeProposalIndex"
        :format="activeFormat"
        :reference="liveReference"
        :actions="currentSceneActions"
        :proposals="activePendingProposals"
        :is-running="isRunningTool"
        :running-label="runningLabel"
        :toast="toast"
        :drawer-open="bridgePanelOpen"
        :is-dark="isDark"
        :is-zh="isZh"
        @run-action="runSceneAction"
        @locate-reference="locateCurrentReference"
        @locate-proposal="locateProposal"
        @accept="handleAcceptProposal"
        @reject="handleRejectProposal"
        @accept-all="handleAcceptAll"
        @reject-all="handleRejectAll"
        @dismiss-toast="dismissToast"
      />

      <!-- Slide-over DevTools Drawer (closed by default; keeps all benchmark hooks) -->
      <AgentDevToolsDrawer
        :open="bridgePanelOpen"
        :is-dark="isDark"
        :is-zh="isZh"
        :web-mcp-available="webMcpAvailable"
        :bridge-sessions="bridgeSessions"
        :all-formats-accept="ALL_FORMATS_ACCEPT"
        :bridge-schema-format="bridgeSchemaFormat"
        :bridge-schema-preview="bridgeSchemaPreview"
        :bridge-rpc-input="bridgeRpcInput"
        :bridge-rpc-output="bridgeRpcOutput"
        :is-running-bridge-rpc="isRunningBridgeRpc"
        :preview-data-url="previewDataUrl"
        :preview-meta-label="previewMetaLabel"
        :global-handle-enabled="globalHandleEnabled"
        :active-tool-definitions="activeToolDefinitions"
        :selected-tool-name="selectedToolName"
        :tool-args-json="toolArgsJson"
        :last-tool-output="lastToolOutput"
        :is-running-tool="isRunningTool"
        :last-saved-info="lastSavedInfo"
        @close="bridgePanelOpen = false"
        @update:bridge-schema-format="bridgeSchemaFormat = $event"
        @update:bridge-rpc-input="bridgeRpcInput = $event"
        @update:global-handle-enabled="globalHandleEnabled = $event"
        @update:selected-tool-name="selectedToolName = $event"
        @update:tool-args-json="toolArgsJson = $event"
        @select-preset="setBridgeRpcPreset"
        @run-rpc="runBridgeRpc"
        @clear-preview="clearPreviewCapture"
        @headless-open="onBridgeHeadlessOpen"
        @close-session="closeHeadlessSession"
        @toggle-global="onToggleGlobalHandle"
        @apply-tool-template="applyToolTemplate"
        @run-tool="runConsoleTool"
        @save-local="handleSaveLocal"
        @reload-saved="handleReloadSavedBytes"
      />
    </div>
  </DemoStageShell>
</template>

<script setup lang="ts">
import { computed, defineAsyncComponent, nextTick, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import { useRoute } from "vue-router"
import {
  formatOfficeMessage,
  resolveOfficeMessages,
  type OfficeAgentToolDefinition,
  type OfficeEditApplyMode,
  type OfficeEditProposal,
  type OfficeEditableSession,
  type OfficeFormat,
} from "@arcships/office-interaction"
import { validateAndDetectSourceFormat } from "@arcships/office-runtime/source-format"
import { OfficeLoadError } from "@arcships/office-runtime"
import { createBlankDocumentModel, setWasmSource } from "@arcships/docx-core"
import { bundledDocxWasmUrl } from "@arcships/docx-core/wasm-url"
import { DocxEditorViewer, useDocxAgentSession, useDocxEditor } from "@arcships/vue-docx"
import {
  useXlsxAgentSession,
  useXlsxViewerController,
  XlsxViewer,
  type XlsxAgentSession,
} from "@arcships/vue-xlsx"
import type { XlsxViewerController } from "@arcships/xlsx-core"
import { PptxEditor } from "@arcships/vue-pptx"
import { PdfEditor } from "@arcships/vue-pdf"
import {
  attachBroadcastChannelBridge,
  attachWindowMessageBridge,
  createMcpHandler,
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
  mountGlobalBridge,
  toAnthropicTools,
  toGeminiTools,
  toOpenAITools,
} from "@arcships/office-agent"
import { OfficeIcon } from "@arcships/vue-ui"
import DemoStageShell from "../site/components/DemoStageShell.vue"
import AgentWorkspaceIsland from "../site/components/AgentWorkspaceIsland.vue"
import AgentDevToolsDrawer from "../site/components/AgentDevToolsDrawer.vue"
import {
  cellToA1,
  parseA1Cell,
  truncateSnippet,
  type BridgeRpcPresetId,
  type BridgeSchemaFormat,
  type BridgeSessionView,
  type LiveDocumentReference,
  type WorkspaceSceneAction,
  type WorkspaceToast,
} from "../site/components/agent-workspace-types"
import { useSiteLocale } from "../site/site-theme"
import { createDemoOfdSampleBytes } from "../lib/demo-ofd-sample"
import { readDemoTheme } from "../lib/demo-visual-settings"

// Lazy-load OFD editor so /agent-workspace adds 0 KB to the initial bundle.
const OfdEditor = defineAsyncComponent(() =>
  import("@arcships/vue-ofd").then((mod) => mod.OfdEditor),
)

let docxWasmConfigured = false
function ensureDocxWasmSource(): void {
  if (docxWasmConfigured) return
  try {
    setWasmSource(bundledDocxWasmUrl)
  } catch {
    // Ignore if already initialized by an earlier route/editor instance.
  }
  docxWasmConfigured = true
}
ensureDocxWasmSource()

const ALL_FORMATS_ACCEPT = [
  ".docx", ".docm", ".dotx", ".dotm", ".wps", ".wpt", ".doc", ".dot", ".rtf",
  ".mht", ".mhtml", ".xml", ".odt", ".ott", ".odm", ".otm", ".oth", ".fodt",
  ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".et", ".ett", ".xls", ".xlt",
  ".html", ".htm", ".ods", ".ots", ".csv", ".tsv", ".tab",
  ".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".dps", ".dpt",
  ".ppt", ".pps", ".pot", ".odp", ".otp",
  ".pdf", ".pages", ".numbers", ".key",
  ".ofd",
  ".kdoc", ".ksheet", ".kslide",
].join(",")

const { isZh, t } = useSiteLocale()
const officeMessages = computed(() => resolveOfficeMessages(isZh.value ? "zh-CN" : "en-US"))

const DEFAULT_SAMPLES: Record<OfficeFormat, { path: string; name: string }> = {
  docx: { path: "/samples/invoice-table.docx", name: "invoice-table.docx" },
  xlsx: { path: "/samples/sales-table.xlsx", name: "sales-table.xlsx" },
  pptx: { path: "/samples/deck-structure.pptx", name: "deck-structure.pptx" },
  pdf: { path: "/samples/pdf-acroform-annotations.pdf", name: "pdf-acroform-annotations.pdf" },
  ofd: { path: "", name: "demo-sample.ofd" },
}

const formatTabs: Array<{ id: OfficeFormat; label: string }> = [
  { id: "docx", label: "DOCX" },
  { id: "xlsx", label: "XLSX" },
  { id: "pptx", label: "PPTX" },
  { id: "pdf", label: "PDF" },
  { id: "ofd", label: "OFD" },
]

const route = useRoute()
const isDark = ref(readDemoTheme() === "dark")
watch(() => route.fullPath, () => {
  const nextDark = readDemoTheme() === "dark"
  if (isDark.value !== nextDark) {
    isDark.value = nextDark
    docxEditor.setDocumentTheme(nextDark ? "dark" : "light")
  }
})

const activeFormat = ref<OfficeFormat>("docx")
const applyMode = ref<OfficeEditApplyMode>("review")
const activeProposalIndex = ref(0)
const statusMessage = ref(t("正在初始化工作台…", "Initializing workspace…"))
const selectedToolName = ref("")
const toolArgsJson = ref("{}")
const lastToolOutput = ref("")
const isRunningTool = ref(false)
const runningActionId = ref<string | null>(null)
const runningLabel = ref<string | null>(null)

// Animated sliding thumb for top-bar format switcher
const fmtBtnRefs = ref<(HTMLButtonElement | null)[]>([])
const fmtThumbStyle = ref<{ transform: string; width: string }>({
  transform: "translateX(0px)",
  width: "0px",
})

function setFmtBtnRef(el: unknown, index: number): void {
  fmtBtnRefs.value[index] = el instanceof HTMLButtonElement ? el : null
}

function syncFmtThumb(): void {
  const idx = formatTabs.findIndex((tab) => tab.id === activeFormat.value)
  const btn = fmtBtnRefs.value[idx]
  if (!btn) return
  fmtThumbStyle.value = {
    transform: `translateX(${btn.offsetLeft}px)`,
    width: `${btn.offsetWidth}px`,
  }
}

watch(activeFormat, async () => {
  await nextTick()
  syncFmtThumb()
})
const lastSavedInfo = ref<{ byteLength: number; hash: string } | null>(null)
const stateTick = ref(0)
const formatErrorBanner = ref<{ code: string; message: string } | null>(null)
const formatLoadFailed = ref(false)
const lastErrorFileName = ref("")
const isLoadingDocument = ref(false)
const uploadedSourceFormat = ref<string | null>(null)
const uploadedIsLegacy = ref(false)
const referenceCleared = ref(false)
let activeLoadSeq = 0

// Transient toast feedback
const toast = ref<WorkspaceToast | null>(null)
let toastSeq = 0
let toastTimer: ReturnType<typeof setTimeout> | null = null

function showToast(tone: WorkspaceToast["tone"], title: string, detail?: string): void {
  if (toastTimer) clearTimeout(toastTimer)
  toast.value = { id: ++toastSeq, tone, title, detail }
  toastTimer = setTimeout(() => {
    toast.value = null
    toastTimer = null
  }, 2200)
}

function dismissToast(): void {
  if (toastTimer) clearTimeout(toastTimer)
  toastTimer = null
  toast.value = null
}

// DevTools / Agent Bridge state
const bridgePanelOpen = ref(false)
const bridgeSchemaFormat = ref<BridgeSchemaFormat>("native")
const bridgeSessions = ref<BridgeSessionView[]>([])
const bridgeRpcInput = ref(
  JSON.stringify(
    {
      jsonrpc: "2.0",
      id: 1,
      method: "office/listSessions",
      params: {},
    },
    null,
    2,
  ),
)
const bridgeRpcOutput = ref("")
const isRunningBridgeRpc = ref(false)
const previewDataUrl = ref("")
const previewMetaLabel = ref("Preview capture")
const globalHandleEnabled = ref(false)

interface PreviewBoxItem {
  id: string
  role: string
  label?: string
  x: number
  y: number
  width: number
  height: number
}

interface PreviewCapturePayload {
  width: number
  height: number
  mimeType: "image/png"
  base64: string
  boxes: PreviewBoxItem[]
}

const FALLBACK_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="

function decodePngBase64(b64: string): Uint8Array {
  const bin = atob(b64)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i)
  return out
}

function clearPreviewCapture(): void {
  previewDataUrl.value = ""
  previewMetaLabel.value = isZh.value ? "预览截图" : "Preview capture"
}

function captureViewerPreview(): PreviewCapturePayload {
  const emptyFallback: PreviewCapturePayload = {
    width: 1,
    height: 1,
    mimeType: "image/png",
    base64: FALLBACK_PNG_BASE64,
    boxes: [],
  }
  if (typeof document === "undefined") return emptyFallback
  try {
    const container = document.querySelector<HTMLElement>('[data-testid="workspace-canvas"]')
    if (!container) return emptyFallback
    const containerRect = container.getBoundingClientRect()
    const srcWidth = Math.max(1, Math.round(containerRect.width || container.clientWidth || 640))
    const srcHeight = Math.max(1, Math.round(containerRect.height || container.clientHeight || 360))
    const maxWidth = 960
    const scale = srcWidth > maxWidth ? maxWidth / srcWidth : 1
    const width = Math.max(1, Math.round(srcWidth * scale))
    const height = Math.max(1, Math.round(srcHeight * scale))

    const boxes: PreviewBoxItem[] = []
    const candidates = container.querySelectorAll<HTMLElement>(
      "canvas, svg, [role='gridcell'], [data-slide-id], h1, h2, h3, p, table",
    )
    let boxIdx = 0
    for (const el of candidates) {
      if (boxes.length >= 40) break
      const rect = el.getBoundingClientRect()
      if (rect.width < 2 || rect.height < 2) continue
      const x = Math.round((rect.left - containerRect.left) * scale)
      const y = Math.round((rect.top - containerRect.top) * scale)
      const w = Math.round(rect.width * scale)
      const h = Math.round(rect.height * scale)
      if (x + w < 0 || y + h < 0 || x > width || y > height) continue
      const text = el.textContent?.trim().slice(0, 48)
      boxes.push({
        id: el.getAttribute("data-testid") ?? `box-${boxIdx++}`,
        role: el.getAttribute("role") ?? el.tagName.toLowerCase(),
        ...(text ? { label: text } : {}),
        x: Math.max(0, x),
        y: Math.max(0, y),
        width: Math.max(1, Math.min(w, width - Math.max(0, x))),
        height: Math.max(1, Math.min(h, height - Math.max(0, y))),
      })
    }

    const outCanvas = document.createElement("canvas")
    outCanvas.width = width
    outCanvas.height = height
    const ctx = outCanvas.getContext?.("2d")
    if (!ctx) return { ...emptyFallback, boxes }

    ctx.fillStyle = isDark.value ? "#0d0d0d" : "#ffffff"
    ctx.fillRect(0, 0, width, height)

    let drewCanvas = false
    const innerCanvases = container.querySelectorAll<HTMLCanvasElement>("canvas")
    for (const cvs of innerCanvases) {
      if (cvs.width <= 0 || cvs.height <= 0) continue
      const rect = cvs.getBoundingClientRect()
      if (rect.width < 2 || rect.height < 2) continue
      try {
        ctx.drawImage(
          cvs,
          (rect.left - containerRect.left) * scale,
          (rect.top - containerRect.top) * scale,
          rect.width * scale,
          rect.height * scale,
        )
        drewCanvas = true
      } catch {
        // Ignore tainted or unrenderable canvas elements.
      }
    }

    if (!drewCanvas) {
      ctx.strokeStyle = isDark.value ? "#52525b" : "#a1a1aa"
      ctx.lineWidth = 1
      for (const box of boxes) {
        ctx.strokeRect(box.x + 0.5, box.y + 0.5, box.width, box.height)
      }
    }

    const dataUrl = outCanvas.toDataURL("image/png")
    const prefix = "data:image/png;base64,"
    const base64 = dataUrl.startsWith(prefix) ? dataUrl.slice(prefix.length) : FALLBACK_PNG_BASE64
    return { width, height, mimeType: "image/png", base64, boxes }
  } catch {
    return emptyFallback
  }
}

const webMcpAvailable = ref(
  typeof navigator !== "undefined" &&
    Boolean((navigator as { modelContext?: unknown }).modelContext),
)

const bridgeRuntime = createOfficeAgentRuntime({
  loaders: {
    docx: async (ctx) => {
      const mod = await import("@arcships/docx-core/agent")
      return mod.createDocxAgentSession(
        { bytes: ctx.bytes, fileName: ctx.fileName },
        {
          defaultMode: ctx.defaultMode,
          defaultAuthor: ctx.defaultAuthor,
          documentId: ctx.documentId,
          wasmSource: (ctx.wasmSource as string | undefined) ?? bundledDocxWasmUrl,
        },
      )
    },
    xlsx: async (ctx) => {
      const mod = await import("@arcships/xlsx-core/agent")
      return mod.createXlsxAgentSession(
        { bytes: ctx.bytes, fileName: ctx.fileName },
        {
          documentId: ctx.documentId,
          fileName: ctx.fileName,
          wasmSource: ctx.wasmSource as Parameters<typeof mod.createXlsxAgentSession>[1] extends { wasmSource?: infer W } ? W : never,
        },
      )
    },
    pptx: async (ctx) => {
      const mod = await import("@arcships/pptx-core/editor")
      return mod.createPptxAgentSession(
        { bytes: ctx.bytes, fileName: ctx.fileName },
        {
          defaultMode: ctx.defaultMode,
          defaultAuthor: ctx.defaultAuthor,
          documentId: ctx.documentId,
        },
      )
    },
    ofd: async (ctx) => {
      const mod = await import("@arcships/ofd-core/agent")
      return mod.openOfdAgentSession(
        { bytes: ctx.bytes, fileName: ctx.fileName },
        {
          defaultMode: ctx.defaultMode,
          defaultAuthor: ctx.defaultAuthor,
          documentId: ctx.documentId,
        },
      )
    },
    pdf: async (ctx) => {
      const mod = await import("@arcships/vue-pdf/headless")
      return mod.createHeadlessPdfAgentSession(
        { bytes: ctx.bytes, fileName: ctx.fileName, password: ctx.password },
        {
          defaultMode: ctx.defaultMode,
          defaultAuthor: ctx.defaultAuthor,
          fileName: ctx.fileName,
          sourceFormat: ctx.sourceFormat,
          isConvertedFromLegacy: ctx.isConvertedFromLegacy,
          wasmUrl: typeof ctx.wasmSource === "string" ? ctx.wasmSource : undefined,
        },
      )
    },
  },
})

const bridge = createOfficeAgentBridge(bridgeRuntime)
const mcpHandler = createMcpHandler(bridge)
let attachedSessionId: string | null = null
let attachedSessionRef: OfficeEditableSession<OfficeFormat> | null = null
let globalHandleDisposable: { dispose(): void } | null = null
let windowMessageBridgeDisposable: { dispose(): void } | null = null
let broadcastChannelBridgeDisposable: { dispose(): void } | null = null
let unsubscribeBridgeEvents: (() => void) | null = null

// Format-specific editor & session state
const docxMountKey = ref(0)
const docxSourceBytes = shallowRef<Uint8Array | undefined>(undefined)
const docxFileName = ref(DEFAULT_SAMPLES.docx.name)
const docxEditor = useDocxEditor({
  starterModel: createBlankDocumentModel(),
  initialFileName: DEFAULT_SAMPLES.docx.name,
  initialDocumentTheme: isDark.value ? "dark" : "light",
  initialShowTrackedChanges: true,
  initialRevisionDisplay: "inline",
})
const docxAgent = useDocxAgentSession(docxEditor, {
  sourceBytes: () => docxSourceBytes.value,
  fileName: docxFileName.value,
  defaultMode: "review",
  defaultAuthor: "Agent",
})

const xlsxMountKey = ref(0)
const xlsxFileName = ref(DEFAULT_SAMPLES.xlsx.name)
const xlsxBuffer = shallowRef<ArrayBuffer | undefined>(undefined)
const xlsxController = shallowRef<XlsxViewerController | null>(null)
const xlsxAgent = shallowRef<XlsxAgentSession | null>(null)

const pptxMountKey = ref(0)
const pptxSource = shallowRef<File | Uint8Array | null>(null)
const pptxFileName = ref(DEFAULT_SAMPLES.pptx.name)
const pptxInitialZoom = ref(0.56)
const pptxEditorRef = ref<InstanceType<typeof PptxEditor> | null>(null)

const pdfMountKey = ref(0)
const pdfSrc = ref<string | null>(null)
const pdfFileName = ref(DEFAULT_SAMPLES.pdf.name)
const pdfEditorRef = ref<InstanceType<typeof PdfEditor> | null>(null)
const pdfActivePage = ref(1)
const pdfSelectedText = ref("")

const ofdMountKey = ref(0)
const ofdSource = shallowRef<Uint8Array | null>(null)
const ofdFileName = ref(DEFAULT_SAMPLES.ofd.name)
const ofdActivePage = ref(1)
const ofdSelectedText = ref("")
const ofdEditorRef = ref<{
  getSession?: () => OfficeEditableSession<"ofd"> | null
  exportOfdAsPdf?: () => Uint8Array
} | null>(null)
const ofdSession = shallowRef<OfficeEditableSession<"ofd"> | null>(null)

const pdfUrlPolicy = {
  baseUrl: globalThis.location.href,
  allowRelativeUrl: true,
  allowedProtocols: [globalThis.location.protocol, "blob:"],
  allowedOrigins: [globalThis.location.origin],
  allowHttpOnLocalhost: true,
}
let activePdfObjectUrl: string | null = null

const activeFileName = computed(() => {
  if (activeFormat.value === "docx") return docxFileName.value
  if (activeFormat.value === "xlsx") return xlsxFileName.value
  if (activeFormat.value === "pptx") return pptxFileName.value
  if (activeFormat.value === "ofd") return ofdFileName.value
  return pdfFileName.value
})
const displayedFileName = computed(() =>
  formatLoadFailed.value ? (lastErrorFileName.value || "—") : activeFileName.value,
)
const activeFormatLabel = computed(() =>
  formatLoadFailed.value ? "ERROR" : activeFormat.value.toUpperCase(),
)

function extractDocxParagraphText(nodeIndex: number): string {
  const nodes = docxEditor.model?.nodes
  const node = Array.isArray(nodes) ? nodes[nodeIndex] : undefined
  if (!node || typeof node !== "object") return ""
  const rec = node as { children?: unknown; runs?: unknown }
  const items = Array.isArray(rec.children)
    ? rec.children
    : Array.isArray(rec.runs)
      ? rec.runs
      : []
  const parts: string[] = []
  const collect = (list: readonly unknown[]): void => {
    for (const item of list) {
      if (!item || typeof item !== "object") continue
      const child = item as { text?: unknown; children?: unknown; type?: unknown }
      if (child.type === "text" && typeof child.text === "string") {
        parts.push(child.text)
      } else if (typeof child.text === "string" && !Array.isArray(child.children)) {
        parts.push(child.text)
      } else if (Array.isArray(child.children)) {
        collect(child.children)
      }
    }
  }
  collect(items)
  return parts.join("").replace(/\s+/g, " ").trim()
}

const liveReference = computed<LiveDocumentReference | null>(() => {
  void stateTick.value
  if (referenceCleared.value) return null

  if (activeFormat.value === "docx") {
    const sel = docxEditor.selection
    if (sel.kind === "table-cell") {
      return {
        format: "docx",
        anchorLabel: isZh.value
          ? `表格 ${sel.tableIndex + 1} · R${sel.rowIndex + 1}C${sel.cellIndex + 1}`
          : `Table ${sel.tableIndex + 1} · R${sel.rowIndex + 1}C${sel.cellIndex + 1}`,
        isExplicitSelection: true,
        docx: {
          kind: "table-cell",
          tableIndex: sel.tableIndex,
          rowIndex: sel.rowIndex,
          cellIndex: sel.cellIndex,
          text: "",
        },
      }
    }
    const nodeIndex = Math.max(0, sel.nodeIndex)
    const text = extractDocxParagraphText(nodeIndex)
    return {
      format: "docx",
      anchorLabel: `¶${nodeIndex + 1}`,
      snippet: truncateSnippet(text, 34),
      isExplicitSelection: nodeIndex > 0,
      docx: { kind: "paragraph", nodeIndex, text },
    }
  }

  if (activeFormat.value === "xlsx") {
    const ctrl = xlsxController.value
    if (!ctrl) return null
    const sheetName = ctrl.activeSheet?.name || "Sheet1"
    const sheetIndex = ctrl.activeSheetIndex ?? 0
    const sel = ctrl.selection
    const startRow = sel ? Math.min(sel.start.row, sel.end.row) : 0
    const startCol = sel ? Math.min(sel.start.col, sel.end.col) : 0
    const endRow = sel ? Math.max(sel.start.row, sel.end.row) : startRow
    const endCol = sel ? Math.max(sel.start.col, sel.end.col) : startCol
    const startCellA1 = cellToA1(startRow, startCol)
    const endCellA1 = cellToA1(endRow, endCol)
    const rangeA1 = startCellA1 === endCellA1 ? startCellA1 : `${startCellA1}:${endCellA1}`
    const displayAddr = ctrl.selectedRangeAddress || rangeA1
    const cellValue = String(ctrl.selectedCellFormula || ctrl.selectedValue || "").trim()
    return {
      format: "xlsx",
      anchorLabel: `${sheetName}!${displayAddr}`,
      snippet: truncateSnippet(cellValue, 26),
      isExplicitSelection: Boolean(sel),
      xlsx: {
        sheetName,
        sheetIndex,
        rangeA1: displayAddr,
        startCellA1,
        startRow,
        startCol,
        endRow,
        endCol,
        cellValue,
      },
    }
  }

  if (activeFormat.value === "pptx") {
    const editor = pptxEditorRef.value?.editor
    const slideIndex = editor?.activeSlideIndex?.value ?? 0
    const slide = editor?.activeSlide?.value
    const slideId = slide?.id ?? ""
    const selectedEls = editor?.selectedElements?.value ?? []
    const firstEl = selectedEls[0] as { id?: string; name?: string; type?: string; text?: string } | undefined
    const slideLabel = isZh.value ? `第 ${slideIndex + 1} 页` : `Slide ${slideIndex + 1}`
    const elLabel = firstEl
      ? (firstEl.name || (firstEl.type ? firstEl.type : (isZh.value ? "元素" : "Shape")))
      : undefined
    return {
      format: "pptx",
      anchorLabel: elLabel ? `${slideLabel} · ${elLabel}` : slideLabel,
      snippet: truncateSnippet(typeof firstEl?.text === "string" ? firstEl.text : undefined, 28),
      isExplicitSelection: selectedEls.length > 0,
      pptx: {
        slideIndex,
        slideId,
        elementId: firstEl?.id,
        elementLabel: elLabel,
      },
    }
  }

  if (activeFormat.value === "pdf") {
    const pageNumber = Math.max(1, pdfActivePage.value)
    return {
      format: "pdf",
      anchorLabel: isZh.value ? `第 ${pageNumber} 页` : `Page ${pageNumber}`,
      snippet: truncateSnippet(pdfSelectedText.value, 32),
      isExplicitSelection: Boolean(pdfSelectedText.value),
      pdf: {
        pageIndex: pageNumber - 1,
        pageNumber,
        selectedText: pdfSelectedText.value || undefined,
      },
    }
  }

  const pageNumber = Math.max(1, ofdActivePage.value)
  return {
    format: "ofd",
    anchorLabel: isZh.value ? `第 ${pageNumber} 页` : `Page ${pageNumber}`,
    snippet: truncateSnippet(ofdSelectedText.value, 32),
    isExplicitSelection: Boolean(ofdSelectedText.value),
    ofd: {
      pageIndex: pageNumber - 1,
      pageNumber,
      selectedText: ofdSelectedText.value || undefined,
    },
  }
})

// Re-show the reference pill automatically whenever the user picks a new target.
watch(
  () => {
    const sel = docxEditor.selection
    return sel.kind === "table-cell"
      ? `t:${sel.tableIndex}:${sel.rowIndex}:${sel.cellIndex}`
      : `p:${sel.nodeIndex}`
  },
  () => {
    if (activeFormat.value === "docx") referenceCleared.value = false
  },
)

watch(
  () => xlsxController.value?.selectedRangeAddress,
  () => {
    if (activeFormat.value === "xlsx") referenceCleared.value = false
  },
)

watch(
  () => [
    pptxEditorRef.value?.editor.activeSlideIndex?.value,
    pptxEditorRef.value?.editor.selectedElementIds?.value?.join(","),
  ],
  () => {
    if (activeFormat.value === "pptx") referenceCleared.value = false
  },
)

const currentSceneActions = computed<readonly WorkspaceSceneAction[]>(() => {
  const refTarget = liveReference.value

  if (activeFormat.value === "docx") {
    const nodeIndex = refTarget?.docx?.kind === "paragraph" ? refTarget.docx.nodeIndex : 0
    const currentText = refTarget?.docx?.kind === "paragraph" ? refTarget.docx.text : ""
    const refinedText = currentText
      ? (currentText.includes("(Reviewed)") || currentText.includes("（已审阅）")
          ? currentText
          : `${currentText}${isZh.value ? "（已润色审阅）" : " (Reviewed)"}`)
      : (isZh.value ? "摘要已更新并完成表达润色。" : "Executive Summary — Reviewed and refined for clarity.")

    return [
      {
        id: "polish-paragraph",
        label: t("润色", "Polish"),
        icon: "pen",
        tool: "replace_paragraph_text",
        description: t(`润色第 ${nodeIndex + 1} 段文本`, `Refine paragraph #${nodeIndex + 1}`),
        args: { nodeIndex, text: refinedText },
      },
      {
        id: "add-comment",
        label: t("批注", "Note"),
        icon: "message-square",
        tool: "add_comment",
        description: t(`为第 ${nodeIndex + 1} 段添加审阅批注`, `Add a review note to paragraph #${nodeIndex + 1}`),
        args: {
          nodeIndex,
          text: isZh.value
            ? `请核对第 ${nodeIndex + 1} 段的关键数据与表述。`
            : `Please verify the figures and wording in paragraph #${nodeIndex + 1}.`,
        },
      },
      {
        id: "insert-followup",
        label: t("续写", "Follow-up"),
        icon: "plus",
        tool: "insert_paragraph",
        description: t(`在第 ${nodeIndex + 1} 段后插入跟进说明`, `Insert a follow-up paragraph after #${nodeIndex + 1}`),
        args: {
          afterNodeIndex: nodeIndex,
          text: isZh.value
            ? "后续跟进：请各相关方于本周五前完成确认。"
            : "Follow-up: Please confirm the updated terms before Friday.",
        },
      },
    ]
  }

  if (activeFormat.value === "xlsx") {
    const x = refTarget?.xlsx
    const isMultiRow = Boolean(x && x.endRow > x.startRow)
    const rangeA1 = x?.rangeA1 || "A1:D5"
    const startCellA1 = x?.startCellA1 || "A1"

    let totalCells: Array<{ cell: string; value?: string; formula?: string }>
    if (x && isMultiRow) {
      const targetRow = x.endRow + 1
      if (x.startCol > 0) {
        totalCells = [
          { cell: cellToA1(targetRow, x.startCol - 1), value: isZh.value ? "汇总" : "Total" },
          { cell: cellToA1(targetRow, x.startCol), formula: `=SUM(${x.rangeA1})` },
        ]
      } else {
        totalCells = [
          { cell: cellToA1(targetRow, 0), value: isZh.value ? "汇总" : "Total" },
          { cell: cellToA1(targetRow, 1), formula: `=SUM(${x.rangeA1})` },
        ]
      }
    } else {
      const ctrl = xlsxController.value
      let emptyCol = 8 // default column I
      if (ctrl) {
        for (let c = 0; c < 26; c += 1) {
          const hdr = String(ctrl.getCellDisplayValue({ row: 0, col: c }) ?? "").trim()
          if (!hdr) {
            emptyCol = c
            break
          }
        }
      }
      const headerCell = cellToA1(0, emptyCol)
      const valueCell = cellToA1(1, emptyCol)
      totalCells = [
        { cell: headerCell, value: isZh.value ? "汇总合计" : "Summary Total" },
        { cell: valueCell, formula: "=SUM(G2:G20)" },
      ]
    }

    return [
      {
        id: "insert-total",
        label: t("汇总", "Total"),
        icon: "sigma",
        tool: "write_cells",
        description: t(`写入汇总公式 (${rangeA1})`, `Insert summary total formula for ${rangeA1}`),
        args: { cells: totalCells },
      },
      {
        id: "highlight-range",
        label: t("高亮", "Highlight"),
        icon: "pen",
        tool: "format_range",
        description: t(`加粗强调单元格区域 ${rangeA1}`, `Bold and emphasize ${rangeA1}`),
        args: { range: rangeA1, bold: true },
      },
      {
        id: "add-cell-note",
        label: t("批注", "Note"),
        icon: "message-square",
        tool: "add_comment",
        description: t(`在 ${startCellA1} 添加审阅批注`, `Add review note to ${startCellA1}`),
        args: {
          cell: startCellA1,
          text: isZh.value ? "请复核此处数值来源。" : "Please verify the source figure here.",
        },
      },
    ]
  }

  if (activeFormat.value === "pptx") {
    const slideId = refTarget?.pptx?.slideId || ""
    const slideNum = (refTarget?.pptx?.slideIndex ?? 0) + 1
    return [
      {
        id: "add-takeaway",
        label: t("要点", "Callout"),
        icon: "plus",
        tool: "add_textbox",
        description: t(`在第 ${slideNum} 页添加核心要点文本框`, `Add a key takeaway callout to slide ${slideNum}`),
        args: {
          slideId,
          text: isZh.value ? "核心要点：营收同比增长 24%" : "Key Takeaway: +24% YoY Growth",
          box: { x: 685800, y: 520000, width: 6400000, height: 580000 },
          fontSize: 18,
          bold: true,
        },
      },
      {
        id: "add-summary-slide",
        label: t("新页", "New slide"),
        icon: "layers",
        tool: "add_slide",
        description: t("插入一页浅色背景总结幻灯片", "Insert a new summary slide"),
        args: {
          backgroundColor: "#F8FAFC",
          speakerNotes: isZh.value ? "由协作工作台生成" : "Added from Agent Workspace",
        },
      },
      {
        id: "audit-layout",
        label: t("审计", "Audit"),
        icon: "layout-grid",
        tool: "audit_layout",
        description: t("检查当前演示文稿的排版重叠与边界问题", "Check slides for overlaps and boundary issues"),
        readOnly: true,
        args: {},
      },
    ]
  }

  if (activeFormat.value === "pdf") {
    const pageIndex = refTarget?.pdf?.pageIndex ?? 0
    const pageNum = pageIndex + 1
    const selected = refTarget?.pdf?.selectedText
    const noteText = selected
      ? (isZh.value ? `审阅 "${truncateSnippet(selected, 28)}"：请确认无误。` : `Review "${truncateSnippet(selected, 28)}": please confirm.`)
      : (isZh.value ? `第 ${pageNum} 页审阅注记：请复核签署日期。` : `Page ${pageNum} review note: please verify effective date.`)

    return [
      {
        id: "add-note",
        label: t("注记", "Note"),
        icon: "message-square",
        tool: "add_review_comment",
        description: t(`在第 ${pageNum} 页添加审阅注记`, `Add a review note on page ${pageNum}`),
        args: { pageIndex, x: 72, y: 72, contents: noteText },
      },
      {
        id: "stamp-approved",
        label: t("审批", "Approve"),
        icon: "stamp",
        tool: "insert_free_text",
        description: t(`在第 ${pageNum} 页插入审批通过标注`, `Insert an approval note on page ${pageNum}`),
        args: {
          pageIndex,
          rect: { x: 72, y: 110, width: 220, height: 34 },
          contents: isZh.value ? "已审阅通过" : "Approved in review",
        },
      },
      {
        id: "mark-redaction",
        label: t("脱敏", "Redact"),
        icon: "eye-off",
        tool: "mark_redaction",
        description: t(`在第 ${pageNum} 页标记待脱敏区域`, `Mark a redaction area on page ${pageNum}`),
        args: {
          pageIndex,
          rect: { x: 72, y: 160, width: 140, height: 22 },
          overlayText: "REDACTED",
        },
      },
    ]
  }

  const pageIndex = refTarget?.ofd?.pageIndex ?? 0
  const pageNum = pageIndex + 1
  return [
    {
      id: "highlight-region",
      label: t("高亮", "Highlight"),
      icon: "pen",
      tool: "highlight_ofd_region",
      description: t(`在第 ${pageNum} 页添加高亮标注`, `Highlight a region on page ${pageNum}`),
      args: {
        pageIndex,
        x: 20,
        y: 24,
        width: 64,
        height: 10,
        remark: isZh.value ? "重点核对区域" : "Key review highlight",
      },
    },
    {
      id: "add-note",
      label: t("批注", "Note"),
      icon: "message-square",
      tool: "add_ofd_comment",
      description: t(`在第 ${pageNum} 页添加审阅批注`, `Add a review note on page ${pageNum}`),
      args: {
        pageIndex,
        x: 110,
        y: 28,
        remark: isZh.value ? "请确认签章与抬头一致。" : "Please confirm seal matches header.",
      },
    },
    {
      id: "inspect-seals",
      label: t("签章", "Seals"),
      icon: "shield-check",
      tool: "read_ofd_outline_and_tags",
      description: t("检查当前 OFD 文档的标引与电子签章", "Inspect OFD semantic tags and seals"),
      readOnly: true,
      args: {},
    },
  ]
})

function getActiveSession(): OfficeEditableSession<OfficeFormat> | null {
  if (activeFormat.value === "docx") return docxAgent as OfficeEditableSession<OfficeFormat>
  if (activeFormat.value === "xlsx") return (xlsxAgent.value as OfficeEditableSession<OfficeFormat> | null)
  if (activeFormat.value === "pptx") return (pptxEditorRef.value?.agentSession as OfficeEditableSession<OfficeFormat> | undefined) ?? null
  if (activeFormat.value === "pdf") return (pdfEditorRef.value?.agentSession as OfficeEditableSession<OfficeFormat> | undefined) ?? null
  if (activeFormat.value === "ofd") return (ofdSession.value as OfficeEditableSession<OfficeFormat> | null)
  return null
}

let sessionUnsub: (() => void) | null = null
function refreshBridgeSessions(): void {
  const summaries = bridgeRuntime.listSessions()
  bridgeSessions.value = summaries.map((entry) => {
    const raw = entry as unknown as {
      id: string
      format: string
      fileName?: string
      label?: string
      attached?: boolean
    }
    const isAttached = raw.attached === true || raw.id === attachedSessionId
    return {
      id: raw.id,
      format: raw.format,
      label: raw.fileName ?? raw.label ?? `${raw.format.toUpperCase()} (${raw.id})`,
      attached: isAttached,
    }
  })
}

function syncBridgeAttachedSession(): void {
  const session = getActiveSession()
  if (session === attachedSessionRef) {
    refreshBridgeSessions()
    return
  }
  if (attachedSessionId) {
    try {
      bridgeRuntime.detach(attachedSessionId)
    } catch {
      // Ignore if already detached or closed.
    }
    attachedSessionId = null
    attachedSessionRef = null
  }
  if (session) {
    try {
      const attachOptions = {
        fileName: activeFileName.value,
        capturePreview: () => {
          const payload = captureViewerPreview()
          return {
            bytes: decodePngBase64(payload.base64),
            width: payload.width,
            height: payload.height,
            boxes: payload.boxes.map((b) => ({
              id: b.id,
              type: b.role,
              x: b.x,
              y: b.y,
              width: b.width,
              height: b.height,
              ...(b.label ? { label: b.label } : {}),
            })),
          }
        },
      }
      const managed = bridgeRuntime.attach(session, attachOptions)
      attachedSessionId = typeof managed === "string"
        ? managed
        : ((managed as unknown as { sessionId?: string; id?: string }).sessionId
          ?? (managed as unknown as { id?: string }).id
          ?? null)
      attachedSessionRef = session
    } catch {
      attachedSessionId = null
      attachedSessionRef = null
    }
  }
  refreshBridgeSessions()
}

function resubscribeActiveSession(): void {
  sessionUnsub?.()
  sessionUnsub = null
  const session = getActiveSession()
  if (session) {
    sessionUnsub = session.subscribe(() => {
      stateTick.value += 1
    })
  }
  stateTick.value += 1
  syncToolSelection()
  syncBridgeAttachedSession()
}

const activeSessionState = computed(() => {
  void stateTick.value
  const session = getActiveSession()
  return session?.getState() ?? {
    format: activeFormat.value,
    isDirty: false,
    canUndo: false,
    canRedo: false,
    pendingProposals: [] as readonly OfficeEditProposal[],
  }
})

const activePendingProposals = computed<readonly OfficeEditProposal[]>(
  () => activeSessionState.value.pendingProposals,
)

watch(
  () => activePendingProposals.value.length,
  (len) => {
    if (len === 0) {
      activeProposalIndex.value = 0
    } else if (activeProposalIndex.value >= len) {
      activeProposalIndex.value = len - 1
    }
  },
)

const legacyBannerText = computed(() => {
  const sessionLegacy = activeSessionState.value.isConvertedFromLegacy === true
  const isLegacy = uploadedIsLegacy.value || sessionLegacy
  if (!isLegacy) return ""
  const srcFmt = (
    uploadedSourceFormat.value
    ?? activeSessionState.value.sourceFormat
    ?? activeFormat.value
  ).toUpperCase()
  const target = activeSessionState.value.defaultExportFormat ?? activeFormat.value
  return formatOfficeMessage(officeMessages.value.common.legacyConversion.convertedFromLegacy, {
    format: srcFmt,
    target,
  })
})

const activeToolDefinitions = computed<readonly OfficeAgentToolDefinition[]>(() => {
  void stateTick.value
  return getActiveSession()?.getAgentTools() ?? []
})

const bridgeSchemaPreview = computed(() => {
  const tools = activeToolDefinitions.value
  if (bridgeSchemaFormat.value === "openai") {
    return JSON.stringify(toOpenAITools(tools), null, 2)
  }
  if (bridgeSchemaFormat.value === "anthropic") {
    return JSON.stringify(toAnthropicTools(tools), null, 2)
  }
  if (bridgeSchemaFormat.value === "gemini") {
    return JSON.stringify(toGeminiTools(tools), null, 2)
  }
  if (bridgeSchemaFormat.value === "mcp") {
    const mcpTools = tools.map((tool) => ({
      name: tool.name,
      description: tool.description,
      inputSchema: tool.parameters,
    }))
    return JSON.stringify(mcpTools, null, 2)
  }
  return JSON.stringify(tools, null, 2)
})

const MCP_METHODS = new Set([
  "initialize",
  "ping",
  "tools/list",
  "tools/call",
  "resources/list",
  "resources/read",
])

async function dispatchMcpRequest(request: Record<string, unknown>): Promise<unknown> {
  const handler = mcpHandler as unknown
  if (typeof handler === "function") {
    return (handler as (input: Record<string, unknown>) => Promise<unknown>)(request)
  }
  const obj = handler as { handleRequest?: (input: Record<string, unknown>) => Promise<unknown> }
  if (typeof obj?.handleRequest === "function") {
    return obj.handleRequest(request)
  }
  return bridge.handleRpc(request as never)
}

function buildBridgeRpcPreset(preset: BridgeRpcPresetId): Record<string, unknown> {
  const sessionId = attachedSessionId ?? bridgeSessions.value[0]?.id ?? "active-session"
  const format = activeFormat.value
  switch (preset) {
    case "mcp":
      return { jsonrpc: "2.0", id: 2, method: "tools/list", params: {} }
    case "createDocument":
      return {
        jsonrpc: "2.0",
        id: 3,
        method: "office/createDocument",
        params: {
          format: "docx",
          markdown: "# Agent Draft\n\nCreated via **office/createDocument**.",
        },
      }
    case "query":
      return {
        jsonrpc: "2.0",
        id: 4,
        method: "office/query",
        params: {
          sessionId,
          selector:
            format === "xlsx"
              ? "A1:D5"
              : format === "pptx"
                ? "slide[1] shape"
                : format === "docx"
                  ? "/body/p[0]"
                  : "/page[1]",
        },
      }
    case "mutate":
      return {
        jsonrpc: "2.0",
        id: 5,
        method: "office/mutate",
        params: {
          sessionId,
          verb: "findReplace",
          find: "Summary",
          replace: "Updated Summary",
        },
      }
    case "mergeTemplate":
      return {
        jsonrpc: "2.0",
        id: 6,
        method: "office/mergeTemplate",
        params: {
          sessionId,
          data: {
            company_name: "ArcShips",
            quarter: "Q4",
          },
        },
      }
    case "extractContent":
      return {
        jsonrpc: "2.0",
        id: 7,
        method: "office/extractContent",
        params: {
          sessionId,
          format: "markdown",
        },
      }
    case "validate":
      return {
        jsonrpc: "2.0",
        id: 8,
        method: "office/validate",
        params: { sessionId },
      }
    case "capturePreview":
      return {
        jsonrpc: "2.0",
        id: 9,
        method: "office/capturePreview",
        params: { sessionId },
      }
    case "describe":
      return {
        jsonrpc: "2.0",
        id: 10,
        method: "office/describe",
        params: { sessionId, compact: true },
      }
    case "rawListParts":
      return {
        jsonrpc: "2.0",
        id: 11,
        method: "office/rawListParts",
        params: { sessionId },
      }
    case "rawGet":
      return {
        jsonrpc: "2.0",
        id: 12,
        method: "office/rawGet",
        params: {
          sessionId,
          part:
            format === "docx"
              ? "word/document.xml"
              : format === "xlsx"
                ? "xl/workbook.xml"
                : format === "pptx"
                  ? "ppt/presentation.xml"
                  : format === "ofd"
                    ? "OFD.xml"
                    : "document.xml",
        },
      }
    case "sessions":
    default:
      return { jsonrpc: "2.0", id: 1, method: "office/listSessions", params: {} }
  }
}

function setBridgeRpcPreset(preset: BridgeRpcPresetId): void {
  bridgeRpcInput.value = JSON.stringify(buildBridgeRpcPreset(preset), null, 2)
}

function maybeUpdatePreviewFromRpc(method: string, response: unknown): void {
  if (method !== "office/capturePreview") return
  const result = (response as { result?: Record<string, unknown> } | null)?.result
  if (!result || typeof result !== "object") return
  const dataUrl = typeof result.dataUrl === "string" ? result.dataUrl : ""
  const base64 = typeof result.base64 === "string" ? result.base64 : ""
  const mimeType = typeof result.mimeType === "string" ? result.mimeType : "image/png"
  if (dataUrl.startsWith("data:")) {
    previewDataUrl.value = dataUrl
  } else if (base64.length > 0) {
    previewDataUrl.value = `data:${mimeType};base64,${base64}`
  } else {
    return
  }
  const w = typeof result.width === "number" ? result.width : 0
  const h = typeof result.height === "number" ? result.height : 0
  const boxCount = Array.isArray(result.boxes) ? result.boxes.length : 0
  previewMetaLabel.value = w > 0 && h > 0
    ? `${isZh.value ? "预览" : "Preview"} ${w}×${h} · ${boxCount} boxes`
    : (isZh.value ? "预览截图" : "Preview capture")
}

async function runBridgeRpc(): Promise<void> {
  isRunningBridgeRpc.value = true
  try {
    const parsed = JSON.parse(bridgeRpcInput.value || "{}") as Record<string, unknown>
    const method = typeof parsed?.method === "string" ? parsed.method : ""
    const response = MCP_METHODS.has(method)
      ? await dispatchMcpRequest(parsed)
      : await bridge.handleRpc(parsed as never)
    maybeUpdatePreviewFromRpc(method, response)
    bridgeRpcOutput.value = JSON.stringify(response, null, 2)
    refreshBridgeSessions()
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    bridgeRpcOutput.value = JSON.stringify(
      {
        jsonrpc: "2.0",
        id: null,
        error: { code: -32700, message },
      },
      null,
      2,
    )
  } finally {
    isRunningBridgeRpc.value = false
  }
}

async function onBridgeHeadlessOpen(event: Event): Promise<void> {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  try {
    const bytes = new Uint8Array(await file.arrayBuffer())
    const managed = await bridgeRuntime.open({ bytes, fileName: file.name })
    refreshBridgeSessions()
    const id = (managed as unknown as { id?: string })?.id ?? "session"
    statusMessage.value = t(
      `后台内存已打开：${file.name} (${id})`,
      `Opened headless session: ${file.name} (${id})`,
    )
    bridgeRpcOutput.value = JSON.stringify(
      { opened: true, id, fileName: file.name, byteLength: bytes.byteLength },
      null,
      2,
    )
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`后台打开失败：${message}`, `Headless open failed: ${message}`)
    bridgeRpcOutput.value = JSON.stringify({ opened: false, error: message }, null, 2)
  } finally {
    input.value = ""
  }
}

async function closeHeadlessSession(sessionId: string): Promise<void> {
  try {
    const runtime = bridgeRuntime as unknown as {
      close?: (id: string) => Promise<void> | void
      closeSession?: (id: string) => Promise<void> | void
    }
    if (typeof runtime.close === "function") {
      await runtime.close(sessionId)
    } else if (typeof runtime.closeSession === "function") {
      await runtime.closeSession(sessionId)
    }
    refreshBridgeSessions()
    statusMessage.value = t(`已关闭后台会话：${sessionId}`, `Closed headless session: ${sessionId}`)
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`关闭会话失败：${msg}`, `Close session failed: ${msg}`)
  }
}

function onToggleGlobalHandle(): void {
  if (globalHandleEnabled.value) {
    if (!globalHandleDisposable) {
      globalHandleDisposable = mountGlobalBridge(bridge, {
        propertyName: "__AGENTIC_OFFICE__",
        exposeMcp: true,
      })
    }
    statusMessage.value = t("已挂载全局句柄 window.__AGENTIC_OFFICE__", "Mounted window.__AGENTIC_OFFICE__")
  } else {
    globalHandleDisposable?.dispose()
    globalHandleDisposable = null
    statusMessage.value = t("已卸载全局句柄 window.__AGENTIC_OFFICE__", "Unmounted window.__AGENTIC_OFFICE__")
  }
}

function syncToolSelection(): void {
  const tools = activeToolDefinitions.value
  if (tools.length === 0) return
  if (!tools.some((tool) => tool.name === selectedToolName.value)) {
    const firstAction = currentSceneActions.value[0]
    selectedToolName.value = firstAction?.tool ?? tools[0].name
    toolArgsJson.value = JSON.stringify(firstAction?.args ?? {}, null, 2)
  }
}

function applyToolTemplate(): void {
  const match = currentSceneActions.value.find((a) => a.tool === selectedToolName.value)
  const templateArgs = match
    ? resolveActionArgs(match.tool, match.args)
    : resolveActionArgs(selectedToolName.value, {})
  toolArgsJson.value = JSON.stringify(templateArgs, null, 2)
}

function mountXlsxFromBuffer(buffer: ArrayBuffer, fileName: string): void {
  xlsxBuffer.value = buffer
  xlsxFileName.value = fileName
  const ctrl = useXlsxViewerController({
    file: buffer,
    fileName,
    useWorker: false,
    readOnly: false,
    urlPolicy: {
      baseUrl: globalThis.location.href,
      allowedProtocols: ["https:"],
      allowedOrigins: [globalThis.location.origin],
      allowHttpOnLocalhost: true,
    },
  })
  const agent = useXlsxAgentSession(ctrl, { fileName })
  xlsxController.value = ctrl
  xlsxAgent.value = agent
  xlsxMountKey.value += 1
  if (activeFormat.value === "xlsx") {
    resubscribeActiveSession()
  }
}

function setPdfBlobUrl(bytes: Uint8Array, fileName: string): void {
  if (activePdfObjectUrl) {
    URL.revokeObjectURL(activePdfObjectUrl)
    activePdfObjectUrl = null
  }
  const exactCopy = new Uint8Array(bytes.byteLength)
  exactCopy.set(bytes)
  const blob = new Blob([exactCopy.buffer], { type: "application/pdf" })
  activePdfObjectUrl = URL.createObjectURL(blob)
  pdfFileName.value = fileName
  pdfSrc.value = activePdfObjectUrl
  pdfActivePage.value = 1
  pdfSelectedText.value = ""
  pdfMountKey.value += 1
}

async function fetchSampleBytes(format: OfficeFormat): Promise<Uint8Array> {
  const sample = DEFAULT_SAMPLES[format]
  const response = await fetch(sample.path)
  if (!response.ok) throw new Error(`HTTP ${response.status} loading ${sample.path}`)
  return new Uint8Array(await response.arrayBuffer())
}

async function loadBytesIntoFormat(format: OfficeFormat, bytes: Uint8Array, fileName: string): Promise<void> {
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  if (format === "docx") {
    ensureDocxWasmSource()
    docxSourceBytes.value = copy
    docxFileName.value = fileName
    const file = new File([copy.buffer], fileName, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    })
    await docxEditor.importDocxFile(file)
    if (docxEditor.importError) {
      throw docxEditor.importError
    }
    docxEditor.setShowTrackedChanges(true)
    docxEditor.setRevisionDisplay("inline")
    docxAgent.syncFromController()
    docxMountKey.value += 1
  } else if (format === "xlsx") {
    mountXlsxFromBuffer(copy.buffer, fileName)
  } else if (format === "pptx") {
    pptxFileName.value = fileName
    pptxSource.value = new File([copy.buffer], fileName, {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    })
    pptxMountKey.value += 1
  } else if (format === "ofd") {
    ofdFileName.value = fileName
    ofdSource.value = copy
    ofdActivePage.value = 1
    ofdSelectedText.value = ""
    ofdMountKey.value += 1
  } else {
    setPdfBlobUrl(copy, fileName)
  }
  stateTick.value += 1
}

const loadedFormats = new Set<OfficeFormat>()
async function ensureFormatLoaded(format: OfficeFormat): Promise<void> {
  if (loadedFormats.has(format)) {
    formatLoadFailed.value = false
    isLoadingDocument.value = false
    resubscribeActiveSession()
    return
  }
  const seq = ++activeLoadSeq
  isLoadingDocument.value = true
  formatLoadFailed.value = false
  statusMessage.value = t(
    `正在加载示例 ${DEFAULT_SAMPLES[format].name}…`,
    `Loading sample ${DEFAULT_SAMPLES[format].name}…`,
  )
  try {
    const bytes = format === "ofd"
      ? createDemoOfdSampleBytes()
      : await fetchSampleBytes(format)
    if (seq !== activeLoadSeq) return
    await loadBytesIntoFormat(format, bytes, DEFAULT_SAMPLES[format].name)
    if (seq !== activeLoadSeq) return
    loadedFormats.add(format)
    activeFormat.value = format
    statusMessage.value = t(
      `已就绪：${DEFAULT_SAMPLES[format].name}`,
      `Ready: ${DEFAULT_SAMPLES[format].name}`,
    )
  } catch (error) {
    if (seq !== activeLoadSeq) return
    formatLoadFailed.value = true
    lastErrorFileName.value = DEFAULT_SAMPLES[format].name
    const msg = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`加载失败：${msg}`, `Load failed: ${msg}`)
  } finally {
    if (seq === activeLoadSeq) {
      isLoadingDocument.value = false
      setTimeout(resubscribeActiveSession, 50)
    }
  }
}

function resetTransientWorkspaceState(): void {
  referenceCleared.value = false
  activeProposalIndex.value = 0
  lastSavedInfo.value = null
  lastToolOutput.value = ""
  selectedToolName.value = ""
  formatErrorBanner.value = null
  formatLoadFailed.value = false
  lastErrorFileName.value = ""
  uploadedSourceFormat.value = null
  uploadedIsLegacy.value = false
  pdfSelectedText.value = ""
  ofdSelectedText.value = ""
  dismissToast()
  clearPreviewCapture()
}

function switchFormat(format: OfficeFormat): void {
  resetTransientWorkspaceState()
  activeFormat.value = format
  void ensureFormatLoaded(format)
}

function formatErrorMessageForCode(code: string, fallback: string): string {
  const dict = officeMessages.value.common.formatErrors as Record<string, string | undefined>
  return dict[code] ?? fallback
}

async function onLocalFileChange(event: Event): Promise<void> {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  const seq = ++activeLoadSeq
  resetTransientWorkspaceState()
  isLoadingDocument.value = true
  try {
    const bytes = new Uint8Array(await file.arrayBuffer())
    if (seq !== activeLoadSeq) return
    const detected = validateAndDetectSourceFormat({
      bytes,
      fileName: file.name,
      contentType: file.type,
    })
    const targetFormat: OfficeFormat = detected?.family ?? activeFormat.value
    const sourceFmt = detected?.format ?? targetFormat
    const isLegacy = Boolean(detected && detected.format !== detected.family)

    let loadBytes = bytes
    let loadName = file.name
    let finalLegacy = isLegacy
    if (
      targetFormat === "pdf" &&
      (sourceFmt === "pages" || sourceFmt === "numbers" || sourceFmt === "key")
    ) {
      const { extractIworkPreviewPdf } = await import("@arcships/vue-pdf")
      if (seq !== activeLoadSeq) return
      const extracted = extractIworkPreviewPdf(bytes, {
        fileName: file.name,
        detectedFormat: sourceFmt,
        sourceKind: "file",
      })
      loadBytes = extracted.pdfBytes
      loadName = file.name.replace(/\.(pages|numbers|key)$/i, ".pdf")
      finalLegacy = true
    }

    await loadBytesIntoFormat(targetFormat, loadBytes, loadName)
    if (seq !== activeLoadSeq) return

    uploadedSourceFormat.value = sourceFmt
    uploadedIsLegacy.value = finalLegacy
    loadedFormats.add(targetFormat)
    activeFormat.value = targetFormat
    statusMessage.value = t(
      `已打开 ${file.name} (${sourceFmt.toUpperCase()} → ${targetFormat.toUpperCase()})`,
      `Opened ${file.name} (${sourceFmt.toUpperCase()} → ${targetFormat.toUpperCase()})`,
    )
    setTimeout(resubscribeActiveSession, 50)
  } catch (error) {
    if (seq !== activeLoadSeq) return
    uploadedSourceFormat.value = null
    uploadedIsLegacy.value = false
    lastSavedInfo.value = null
    formatLoadFailed.value = true
    lastErrorFileName.value = file.name
    if (error instanceof OfficeLoadError) {
      const friendly = formatErrorMessageForCode(error.code, error.message)
      formatErrorBanner.value = { code: error.code, message: friendly }
      statusMessage.value = `${error.code}: ${friendly}`
    } else {
      const msg = error instanceof Error ? error.message : String(error)
      formatErrorBanner.value = { code: "INVALID_SOURCE", message: msg }
      statusMessage.value = t(`打开失败：${msg}`, `Open failed: ${msg}`)
    }
  } finally {
    if (seq === activeLoadSeq) {
      isLoadingDocument.value = false
    }
    input.value = ""
  }
}

function clearReference(): void {
  referenceCleared.value = true
  pdfSelectedText.value = ""
  ofdSelectedText.value = ""
}

function onCanvasPointerSelection(): void {
  if (typeof window === "undefined") return
  if (activeFormat.value === "pdf" || activeFormat.value === "ofd") {
    const selected = window.getSelection()?.toString().replace(/\s+/g, " ").trim() ?? ""
    if (selected.length > 0) {
      if (activeFormat.value === "pdf") {
        pdfSelectedText.value = selected
      } else {
        ofdSelectedText.value = selected
      }
      referenceCleared.value = false
    }
  }
}

function onPdfActivePageChange(pageNumber: number): void {
  pdfActivePage.value = Math.max(1, pageNumber)
}

function locateCurrentReference(): void {
  const refTarget = liveReference.value
  if (!refTarget) return
  if (refTarget.docx) {
    if (refTarget.docx.kind === "paragraph") {
      const idx = refTarget.docx.nodeIndex
      docxEditor.selectParagraph(idx)
      const host = document.querySelector<HTMLElement>(
        `[data-docx-paragraph-host="true"][data-node-index="${idx}"], [data-node-index="${idx}"]`,
      )
      host?.scrollIntoView({ behavior: "smooth", block: "center" })
    }
    return
  }
  if (refTarget.xlsx && xlsxController.value) {
    xlsxController.value.selectRange({
      start: { row: refTarget.xlsx.startRow, col: refTarget.xlsx.startCol },
      end: { row: refTarget.xlsx.endRow, col: refTarget.xlsx.endCol },
    })
    return
  }
  if (refTarget.pptx && pptxEditorRef.value) {
    const ed = pptxEditorRef.value.editor
    if (refTarget.pptx.slideId) {
      ed.setActiveSlideById(refTarget.pptx.slideId)
    } else {
      ed.setActiveSlide(refTarget.pptx.slideIndex)
    }
    if (refTarget.pptx.elementId) {
      ed.selectElements([refTarget.pptx.elementId])
    }
    return
  }
  const pageCanvas = document.querySelector<HTMLElement>('[data-testid="workspace-canvas"] canvas')
  pageCanvas?.scrollIntoView({ behavior: "smooth", block: "center" })
}

function locateProposal(proposal: OfficeEditProposal): void {
  const meta = (proposal.metadata ?? {}) as Record<string, unknown>
  const target = proposal.target as { id?: string; locator?: Record<string, unknown> } | undefined
  const locator = (target?.locator ?? {}) as Record<string, unknown>

  if (proposal.format === "docx") {
    const rawIdx = locator.nodeIndex ?? meta.nodeIndex ?? liveReference.value?.docx?.kind === "paragraph"
      ? (locator.nodeIndex ?? meta.nodeIndex ?? (liveReference.value?.docx?.kind === "paragraph" ? liveReference.value.docx.nodeIndex : undefined))
      : undefined
    const nodeIndex = typeof rawIdx === "number" ? rawIdx : Number(rawIdx)
    if (Number.isFinite(nodeIndex) && nodeIndex >= 0) {
      docxEditor.selectParagraph(nodeIndex)
      const host = document.querySelector<HTMLElement>(
        `[data-docx-paragraph-host="true"][data-node-index="${nodeIndex}"], [data-node-index="${nodeIndex}"]`,
      )
      host?.scrollIntoView({ behavior: "smooth", block: "center" })
      return
    }
  } else if (proposal.format === "xlsx" && xlsxController.value) {
    const rawRef = typeof locator.range === "string"
      ? locator.range
      : typeof locator.cell === "string"
        ? locator.cell
        : typeof meta.cell === "string"
          ? meta.cell
          : undefined
    if (rawRef) {
      const [startStr, endStr] = rawRef.split(":")
      const start = parseA1Cell(startStr)
      const end = endStr ? parseA1Cell(endStr) : start
      if (start && end) {
        xlsxController.value.selectRange({ start, end })
        return
      }
    }
  } else if (proposal.format === "pptx" && pptxEditorRef.value) {
    const ed = pptxEditorRef.value.editor
    const slideId = typeof locator.slideId === "string" ? locator.slideId : (typeof meta.slideId === "string" ? meta.slideId : undefined)
    const slideIndex = typeof locator.slideIndex === "number" ? locator.slideIndex : undefined
    const elementId = typeof locator.elementId === "string" ? locator.elementId : undefined
    if (slideId) ed.setActiveSlideById(slideId)
    else if (typeof slideIndex === "number") ed.setActiveSlide(slideIndex)
    if (elementId) ed.selectElements([elementId])
    return
  }

  locateCurrentReference()
}

function summarizeReadOnlyResult(tool: string, value: unknown): string | undefined {
  if (!value || typeof value !== "object") return undefined
  const obj = value as Record<string, unknown>
  if (tool === "audit_layout") {
    const issues = Array.isArray(obj.issues) ? obj.issues.length : undefined
    if (issues !== undefined) {
      return isZh.value ? `发现 ${issues} 处排版提示` : `${issues} layout note${issues === 1 ? "" : "s"} found`
    }
  }
  if (tool === "read_ofd_outline_and_tags") {
    const seals = Array.isArray(obj.seals) ? obj.seals.length : undefined
    if (seals !== undefined) {
      return isZh.value ? `检测到 ${seals} 枚电子签章` : `${seals} seal${seals === 1 ? "" : "s"} detected`
    }
  }
  return undefined
}

async function executeTool(
  tool: string,
  args: Record<string, unknown>,
  options?: { description?: string; actionId?: string; actionLabel?: string; readOnly?: boolean },
): Promise<void> {
  const session = getActiveSession()
  if (!session) {
    const msg = t("当前编辑器尚未就绪", "Editor session is not ready yet")
    statusMessage.value = msg
    showToast("error", msg)
    return
  }
  isRunningTool.value = true
  runningActionId.value = options?.actionId ?? null
  const label = options?.actionLabel ?? options?.description ?? tool
  runningLabel.value = isZh.value ? `正在${label}…` : `${label}…`
  const startedAt = Date.now()
  try {
    const result = await session.applyAgentTransaction(
      { calls: [{ tool, args }], description: options?.description ?? label },
      { mode: applyMode.value, author: "Agent" },
    )
    const elapsed = Date.now() - startedAt
    if (elapsed < 260) {
      await new Promise((resolve) => setTimeout(resolve, 260 - elapsed))
    }
    lastToolOutput.value = JSON.stringify(result, null, 2)
    const first = result.results[0]
    if (first?.ok) {
      const pendingCount = result.proposals.filter((p) => p.status === "pending").length
      if (pendingCount > 0 && applyMode.value === "review") {
        activeProposalIndex.value = Math.max(0, activePendingProposals.value.length - 1)
        statusMessage.value = t(
          `${label} · 已生成 ${pendingCount} 项待审阅提案`,
          `${label} · ${pendingCount} proposal${pendingCount === 1 ? "" : "s"} ready for review`,
        )
      } else {
        const detail = options?.readOnly ? summarizeReadOnlyResult(tool, first.data) : undefined
        const title = options?.readOnly
          ? label
          : (isZh.value ? `已应用 · ${label}` : `Applied · ${label}`)
        statusMessage.value = detail ? `${title} · ${detail}` : title
        showToast("success", title, detail)
      }
    } else {
      const errText = first?.error ?? "unknown error"
      statusMessage.value = t(`${label}失败：${errText}`, `${label} failed: ${errText}`)
      showToast("error", t(`${label}失败`, `${label} failed`), errText)
    }
    stateTick.value += 1
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`操作异常：${message}`, `Action error: ${message}`)
    lastToolOutput.value = JSON.stringify({ ok: false, error: message }, null, 2)
    showToast("error", t("操作失败", "Action failed"), message)
  } finally {
    isRunningTool.value = false
    runningActionId.value = null
    runningLabel.value = null
  }
}

function resolveActionArgs(tool: string, baseArgs: Record<string, unknown>): Record<string, unknown> {
  const args = JSON.parse(JSON.stringify(baseArgs)) as Record<string, unknown>
  if (
    activeFormat.value === "pptx" &&
    (tool === "add_textbox" || tool === "add_shape" || tool === "add_table" || tool === "run_layout_script")
  ) {
    const activeSlideId =
      pptxEditorRef.value?.editor.activeSlide.value?.id ??
      pptxEditorRef.value?.getDeck().slides[0]?.id
    if (activeSlideId && !args.slideId) {
      args.slideId = activeSlideId
    }
  }
  return args
}

function runSceneAction(action: WorkspaceSceneAction): void {
  const resolvedArgs = resolveActionArgs(action.tool, action.args)
  selectedToolName.value = action.tool
  toolArgsJson.value = JSON.stringify(resolvedArgs, null, 2)
  void executeTool(action.tool, resolvedArgs, {
    description: action.description,
    actionId: action.id,
    actionLabel: action.label,
    readOnly: action.readOnly,
  })
}

function runConsoleTool(): void {
  try {
    const parsed = JSON.parse(toolArgsJson.value || "{}")
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new Error(t("参数必须是 JSON 对象", "Arguments must be a JSON object"))
    }
    const resolvedArgs = resolveActionArgs(selectedToolName.value, parsed as Record<string, unknown>)
    toolArgsJson.value = JSON.stringify(resolvedArgs, null, 2)
    void executeTool(selectedToolName.value, resolvedArgs, {
      description: selectedToolName.value,
      actionLabel: selectedToolName.value,
    })
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`JSON 解析失败：${msg}`, `Invalid JSON: ${msg}`)
  }
}

function handleAcceptProposal(proposalId: string): void {
  const ok = getActiveSession()?.acceptProposal(proposalId)
  statusMessage.value = ok
    ? t("已接受修改", "Change accepted")
    : t("无法接受提案", "Could not accept proposal")
  if (ok) showToast("success", t("已接受修改", "Change accepted"))
  stateTick.value += 1
}

function handleRejectProposal(proposalId: string): void {
  const ok = getActiveSession()?.rejectProposal(proposalId)
  statusMessage.value = ok
    ? t("已拒绝并回滚修改", "Change rejected and rolled back")
    : t("无法拒绝提案", "Could not reject proposal")
  if (ok) showToast("neutral", t("已拒绝并回滚修改", "Change rolled back"))
  stateTick.value += 1
}

function handleAcceptAll(): void {
  const count = getActiveSession()?.acceptAllProposals() ?? 0
  statusMessage.value = t(`已接受 ${count} 项修改`, `Accepted ${count} change${count === 1 ? "" : "s"}`)
  showToast("success", statusMessage.value)
  stateTick.value += 1
}

function handleRejectAll(): void {
  const count = getActiveSession()?.rejectAllProposals() ?? 0
  statusMessage.value = t(`已拒绝并回滚 ${count} 项修改`, `Rejected ${count} change${count === 1 ? "" : "s"}`)
  showToast("neutral", statusMessage.value)
  stateTick.value += 1
}

async function sha256Short(bytes: Uint8Array): Promise<string> {
  if (!globalThis.crypto?.subtle) return `${bytes.byteLength}b`
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  const digest = await globalThis.crypto.subtle.digest("SHA-256", copy.buffer)
  return Array.from(new Uint8Array(digest).slice(0, 4))
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("")
}

async function handleSaveLocal(): Promise<void> {
  const session = getActiveSession()
  if (!session) return
  isRunningTool.value = true
  try {
    const res = await session.saveToLocal({ fileName: activeFileName.value })
    const bytes = await session.toBytes()
    const hash = await sha256Short(bytes)
    lastSavedInfo.value = { byteLength: res.byteLength, hash }
    statusMessage.value = t(
      `已保存 ${res.fileName}（${res.byteLength} bytes, ${res.method}）`,
      `Saved ${res.fileName} (${res.byteLength} bytes, ${res.method})`,
    )
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`保存失败：${msg}`, `Save failed: ${msg}`)
  } finally {
    isRunningTool.value = false
  }
}

async function handleReloadSavedBytes(): Promise<void> {
  const session = getActiveSession()
  if (!session) return
  isRunningTool.value = true
  try {
    const format = activeFormat.value
    const bytes = await session.toBytes({
      mode: format === "pdf" ? "rewrite" : "preserve",
    })
    const hash = await sha256Short(bytes)
    lastSavedInfo.value = { byteLength: bytes.byteLength, hash }
    await loadBytesIntoFormat(format, bytes, activeFileName.value)
    statusMessage.value = t(
      `已重载保存字节（${bytes.byteLength} bytes · sha256:${hash}）`,
      `Reloaded saved bytes (${bytes.byteLength} bytes · sha256:${hash})`,
    )
    setTimeout(resubscribeActiveSession, 80)
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error)
    statusMessage.value = t(`往返验证失败：${msg}`, `Round-trip reload failed: ${msg}`)
  } finally {
    isRunningTool.value = false
  }
}

function onPptxSave(result: { method: string; byteLength: number; fileName: string }): void {
  statusMessage.value = t(
    `PPTX 已导出 ${result.fileName}（${result.byteLength} bytes）`,
    `Exported ${result.fileName} (${result.byteLength} bytes)`,
  )
}

function onChildError(error: Error): void {
  statusMessage.value = t(`错误：${error.message}`, `Error: ${error.message}`)
}

function onPdfLoaded(info: { numPages: number }): void {
  statusMessage.value = t(`PDF 已就绪（${info.numPages} 页）`, `PDF ready (${info.numPages} pages)`)
  resubscribeActiveSession()
}

function onPdfError(message: string): void {
  statusMessage.value = t(`PDF 加载失败：${message}`, `PDF load failed: ${message}`)
}

function onOfdLoaded(doc: { pages: readonly unknown[] }): void {
  statusMessage.value = t(`OFD 已就绪（${doc.pages.length} 页）`, `OFD ready (${doc.pages.length} pages)`)
  resubscribeActiveSession()
}

function onOfdSessionChange(session: OfficeEditableSession<"ofd"> | null): void {
  ofdSession.value = session
  if (activeFormat.value === "ofd") resubscribeActiveSession()
}

async function handleExportOfdAsPdf(): Promise<void> {
  const pdfBytes = ofdEditorRef.value?.exportOfdAsPdf?.()
  if (!pdfBytes || pdfBytes.byteLength === 0) {
    statusMessage.value = t("当前 OFD 文档尚未就绪", "OFD document is not ready yet")
    return
  }
  const hash = await sha256Short(pdfBytes)
  lastSavedInfo.value = { byteLength: pdfBytes.byteLength, hash }
  const copy = new Uint8Array(pdfBytes.byteLength)
  copy.set(pdfBytes)
  const blob = new Blob([copy.buffer], { type: "application/pdf" })
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = ofdFileName.value.replace(/\.ofd$/iu, "") + ".pdf"
  anchor.click()
  URL.revokeObjectURL(url)
  statusMessage.value = t(
    `已导出 PDF（${pdfBytes.byteLength} bytes · sha256:${hash}）`,
    `Exported PDF (${pdfBytes.byteLength} bytes · sha256:${hash})`,
  )
}

watch(pptxEditorRef, () => {
  if (activeFormat.value === "pptx") resubscribeActiveSession()
})

watch(pdfEditorRef, () => {
  if (activeFormat.value === "pdf") resubscribeActiveSession()
})

onMounted(() => {
  unsubscribeBridgeEvents = bridgeRuntime.subscribe(() => {
    refreshBridgeSessions()
  })
  if (typeof window !== "undefined") {
    windowMessageBridgeDisposable = attachWindowMessageBridge(bridge, {
      allowedOrigins: [window.location.origin],
    })
  }
  if (typeof BroadcastChannel !== "undefined") {
    broadcastChannelBridgeDisposable = attachBroadcastChannelBridge(bridge)
  }
  void nextTick(() => {
    syncFmtThumb()
  })
  void ensureFormatLoaded("docx")
})

onBeforeUnmount(() => {
  if (toastTimer) clearTimeout(toastTimer)
  sessionUnsub?.()
  unsubscribeBridgeEvents?.()
  unsubscribeBridgeEvents = null
  globalHandleDisposable?.dispose()
  globalHandleDisposable = null
  broadcastChannelBridgeDisposable?.dispose()
  broadcastChannelBridgeDisposable = null
  windowMessageBridgeDisposable?.dispose()
  windowMessageBridgeDisposable = null
  if (attachedSessionId) {
    try {
      bridgeRuntime.detach(attachedSessionId)
    } catch {
      // Ignore if already detached or closed.
    }
    attachedSessionId = null
    attachedSessionRef = null
  }
  void bridgeRuntime.dispose()
  if (activePdfObjectUrl) {
    URL.revokeObjectURL(activePdfObjectUrl)
    activePdfObjectUrl = null
  }
})
</script>

<style scoped>
.aw-fmt-seg {
  align-items: center;
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: 8px;
  display: inline-flex;
  height: 28px;
  padding: 2px;
  position: relative;
}

.aw-fmt-thumb {
  background: var(--background);
  border: 0.5px solid var(--border);
  border-radius: 6px;
  bottom: 2px;
  box-shadow: 0 1px 2px rgb(0 0 0 / 0.06);
  left: 0;
  pointer-events: none;
  position: absolute;
  top: 2px;
  transition:
    transform var(--dur-base) var(--ease-spring),
    width var(--dur-base) var(--ease-spring);
  z-index: 0;
}

.aw-fmt-btn {
  background: transparent;
  border: 0;
  border-radius: 6px;
  color: var(--muted-foreground);
  cursor: pointer;
  font: inherit;
  font-size: 11px;
  font-weight: 500;
  height: 22px;
  letter-spacing: 0.01em;
  line-height: 1;
  padding: 0 8px;
  position: relative;
  transition: color var(--dur-micro) var(--ease-swift);
  white-space: nowrap;
  z-index: 1;
}

.aw-fmt-btn:hover:not(.is-active) {
  color: var(--foreground);
}

.aw-fmt-btn.is-active {
  color: var(--foreground);
  font-weight: 600;
}

.aw-fmt-btn:focus-visible {
  outline: 2px solid var(--ring);
  outline-offset: 1px;
}

.aw-icon-action {
  align-items: center;
  height: 28px;
  justify-content: center;
  min-width: 28px;
  padding: 0;
  width: 28px;
}

.aw-devtools-toggle.is-open {
  background: var(--foreground);
  border-color: var(--foreground);
  color: var(--background);
}

.aw-devtools-toggle.is-open:hover:not(:disabled) {
  background: var(--foreground);
  color: var(--background);
  opacity: 0.92;
}

.aw-alert {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  font-size: 12px;
  gap: 8px 12px;
}

.aw-alert__close {
  margin-left: auto;
}

.aw-alert--legacy {
  background: color-mix(in srgb, #f59e0b 10%, var(--background));
  border: 0.5px solid color-mix(in srgb, #d97706 45%, var(--border));
  border-radius: var(--ds-radius-control, 6px);
  color: #92400e;
  padding: 7px 12px;
}

:global(:root[data-theme="dark"]) .aw-alert--legacy {
  background: color-mix(in srgb, #f59e0b 14%, var(--background));
  border-color: color-mix(in srgb, #f59e0b 45%, var(--border));
  color: #fde68a;
}

.workspace__body {
  height: 100%;
  min-height: 0;
  overflow: hidden;
  position: relative;
  width: 100%;
}

.workspace__canvas {
  background: var(--background);
  height: 100%;
  min-height: 0;
  min-width: 0;
  overflow: hidden;
  width: 100%;
}

/* Keep canvas-level proposal highlights unobtrusive and prevent adjacent
   floating cards from overlapping each other or covering slide/cell text. */
.workspace__canvas :deep(.xlsx-proposal-overlay__box) {
  z-index: 1;
}

.workspace__canvas :deep(.xlsx-proposal-overlay__box:hover),
.workspace__canvas :deep(.xlsx-proposal-overlay__box:focus-within) {
  z-index: 25;
}

.workspace__canvas :deep(.xlsx-proposal-overlay__card) {
  opacity: 0;
  pointer-events: none;
  transition: opacity var(--dur-micro) var(--ease-swift);
  z-index: 26;
}

.workspace__canvas :deep(.xlsx-proposal-overlay__box:hover .xlsx-proposal-overlay__card),
.workspace__canvas :deep(.xlsx-proposal-overlay__box:focus-within .xlsx-proposal-overlay__card),
.workspace__canvas :deep(.xlsx-proposal-overlay__card--expanded) {
  opacity: 1;
  pointer-events: auto;
}

.workspace__canvas :deep(.pptx-editor-proposal-badge) {
  max-inline-size: 200px;
  opacity: 0;
  pointer-events: none;
  transition: opacity var(--dur-micro) var(--ease-swift);
  z-index: 25;
}

.workspace__canvas :deep([data-proposal-pending="true"]:hover > .pptx-editor-proposal-badge),
.workspace__canvas :deep([data-proposal-pending="true"]:focus-within > .pptx-editor-proposal-badge),
.workspace__canvas :deep(.pptx-editor-proposal-badge:hover),
.workspace__canvas :deep(.pptx-editor-proposal-badge:focus-within) {
  max-inline-size: 320px;
  opacity: 1;
  pointer-events: auto;
}

.workspace__pdf-editor,
.workspace__ofd-editor {
  height: 100%;
}

.workspace__canvas :deep(.pptx-editor__stage-wrap) {
  align-items: safe center;
  justify-content: safe center;
  overflow: auto;
}

.workspace__canvas-error {
  align-items: center;
  color: var(--foreground);
  display: flex;
  flex-direction: column;
  gap: 8px;
  height: 100%;
  justify-content: center;
  padding: 24px;
  text-align: center;
}

.workspace__canvas-error strong {
  color: #dc2626;
  font-size: 14px;
}

:global(:root[data-theme="dark"]) .workspace__canvas-error strong {
  color: #fca5a5;
}

.workspace__canvas-error p {
  color: var(--muted-foreground);
  font-size: 13px;
  margin: 0;
  max-width: 520px;
}

.workspace__skeleton {
  align-items: flex-start;
  display: flex;
  height: 100%;
  justify-content: center;
  overflow: hidden;
  padding: 48px 24px;
  width: 100%;
}

.aw-skel-sheet {
  background: var(--background);
  border: 0.5px solid var(--border);
  border-radius: 10px;
  box-shadow: 0 2px 12px rgb(0 0 0 / 0.04);
  display: flex;
  flex-direction: column;
  gap: 14px;
  max-width: 680px;
  padding: 44px 48px;
  width: 100%;
}

.aw-skel-line,
.aw-skel-block {
  animation: aw-shimmer 1.6s ease-in-out infinite;
  background: linear-gradient(
    90deg,
    color-mix(in oklch, var(--foreground) 6%, transparent) 0%,
    color-mix(in oklch, var(--foreground) 11%, transparent) 50%,
    color-mix(in oklch, var(--foreground) 6%, transparent) 100%
  );
  background-size: 200% 100%;
  border-radius: 6px;
  height: 12px;
}

.aw-skel-line--title {
  height: 24px;
  width: 58%;
}

.aw-skel-line--sub {
  width: 42%;
}

.aw-skel-line--med {
  width: 82%;
}

.aw-skel-line--short {
  width: 64%;
}

.aw-skel-gap {
  height: 10px;
}

.aw-skel-block {
  border-radius: 8px;
  height: 140px;
  width: 100%;
}

.aw-stage-enter-active {
  transition:
    opacity 220ms var(--ease-out-expo),
    transform 220ms var(--ease-spring);
}

.aw-stage-leave-active {
  transition:
    opacity 120ms var(--ease-swift),
    transform 120ms var(--ease-swift);
}

.aw-stage-enter-from {
  opacity: 0;
  transform: translateY(4px) scale(0.996);
}

.aw-stage-leave-to {
  opacity: 0;
  transform: translateY(-2px);
}

@keyframes aw-shimmer {
  0% {
    background-position: 200% 0;
  }

  100% {
    background-position: -200% 0;
  }
}

@media (prefers-reduced-motion: reduce) {
  .aw-fmt-thumb,
  .aw-stage-enter-active,
  .aw-stage-leave-active {
    transition: none;
  }

  .aw-skel-line,
  .aw-skel-block {
    animation: none;
  }
}
</style>
