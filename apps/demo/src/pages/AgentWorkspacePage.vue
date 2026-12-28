<template>
  <div class="workspace" data-testid="agent-workspace-page">
    <header class="workspace__header">
      <div class="workspace__title">
        <h1>Agentic Office Workspace</h1>
        <p>统一五格式工作台：支持 50+ 文件格式自动识别、可视化对象引用、L1 内存 Agent 工具调用、修订差异审阅、手动编辑与本地字节无损往返验证。</p>
      </div>
      <div class="workspace__header-actions">
        <div class="workspace__tabs" role="tablist" aria-label="Document format">
          <button
            v-for="tab in formatTabs"
            :key="tab.id"
            type="button"
            role="tab"
            :aria-selected="activeFormat === tab.id"
            :class="['workspace__tab', { 'workspace__tab--active': activeFormat === tab.id }]"
            :data-testid="`workspace-tab-${tab.id}`"
            @click="switchFormat(tab.id)"
          >
            {{ tab.label }}
          </button>
        </div>
        <button
          v-if="activeFormat === 'ofd'"
          type="button"
          class="workspace__btn"
          :disabled="!ofdSource"
          data-testid="workspace-export-ofd-pdf"
          @click="handleExportOfdAsPdf"
        >
          {{ officeMessages.common.legacyConversion.exportAsPdf }}
        </button>
        <label class="workspace__upload">
          <span>打开本地文件</span>
          <input
            type="file"
            :accept="ALL_FORMATS_ACCEPT"
            data-testid="workspace-file-input"
            @change="onLocalFileChange"
          />
        </label>
      </div>
    </header>

    <div
      v-if="formatErrorBanner"
      class="workspace__alert workspace__alert--error"
      role="alert"
      data-testid="workspace-format-error"
      :data-error-code="formatErrorBanner.code"
    >
      <strong>{{ formatErrorBanner.code }}:</strong>
      <span>{{ formatErrorBanner.message }}</span>
      <button type="button" class="workspace__btn workspace__btn--xs" @click="formatErrorBanner = null">关闭</button>
    </div>

    <div
      v-if="legacyBannerText && !formatLoadFailed"
      class="workspace__alert workspace__alert--legacy"
      role="status"
      data-testid="workspace-legacy-banner"
    >
      <span>{{ legacyBannerText }}</span>
    </div>

    <div class="workspace__status-strip">
      <span><strong>格式：</strong><code data-testid="workspace-active-format">{{ activeFormatLabel }}</code></span>
      <span><strong>文件：</strong><span data-testid="workspace-active-file">{{ displayedFileName }}</span></span>
      <span><strong>状态：</strong><span data-testid="workspace-status" role="status">{{ statusMessage }}</span></span>
      <span v-if="lastSavedInfo" data-testid="workspace-saved-info">
        <strong>最近导出：</strong>{{ lastSavedInfo.byteLength }} bytes · <code>{{ lastSavedInfo.hash }}</code>
      </span>
      <span class="workspace__ref-chip" data-testid="workspace-active-ref">
        <strong>引用目标：</strong>{{ activeRefLabel }}
      </span>
    </div>

    <div class="workspace__body">
      <section class="workspace__canvas product-surface" aria-label="Document workspace canvas" data-testid="workspace-canvas">
        <div v-if="formatLoadFailed" class="workspace__canvas-error" role="alert" data-testid="workspace-canvas-error">
          <strong>{{ formatErrorBanner?.code ?? "LOAD_ERROR" }}</strong>
          <p>{{ formatErrorBanner?.message ?? statusMessage }}</p>
        </div>

        <div v-else-if="isLoadingDocument" class="workspace__loading" data-testid="workspace-loading">
          正在加载文档…
        </div>

        <DocxEditorViewer
          v-else-if="activeFormat === 'docx'"
          :key="docxMountKey"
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
          :key="xlsxMountKey"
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
          :key="pptxMountKey"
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
          :key="pdfMountKey"
          :src="pdfSrc"
          :url-policy="pdfUrlPolicy"
          :file-name="pdfFileName"
          default-zoom="fit-width"
          default-mode="annotate"
          annotation-author="Agent Workspace"
          :is-dark="isDark"
          class="workspace__pdf-editor"
          @document-load-success="onPdfLoaded"
          @document-load-error="onPdfError"
        />

        <OfdEditor
          v-else-if="activeFormat === 'ofd' && ofdSource"
          ref="ofdEditorRef"
          :key="ofdMountKey"
          :source="ofdSource"
          :file-name="ofdFileName"
          locale="zh-CN"
          class="workspace__ofd-editor"
          @loaded="onOfdLoaded"
          @error="onChildError"
          @session-change="onOfdSessionChange"
        />

        <div v-else class="workspace__loading">正在初始化 {{ activeFormat.toUpperCase() }} 编辑器…</div>
      </section>

      <aside class="workspace__sidebar" aria-label="Agent Console and Proposal Review">
        <section class="workspace__panel">
          <div class="workspace__panel-head">
            <h2>Agent 审阅与历史</h2>
            <span class="workspace__badge" data-testid="workspace-pending-count">
              {{ activePendingProposals.length }} pending
            </span>
          </div>
          <div class="workspace__mode-row">
            <label>
              <span>应用模式</span>
              <select v-model="applyMode" data-testid="workspace-apply-mode">
                <option value="review">Review (提案审阅)</option>
                <option value="immediate">Immediate (直接应用)</option>
              </select>
            </label>
            <div class="workspace__btn-group">
              <button
                type="button"
                class="workspace__btn"
                :disabled="!activeCanUndo"
                data-testid="workspace-undo"
                @click="handleUndo"
              >
                撤销
              </button>
              <button
                type="button"
                class="workspace__btn"
                :disabled="!activeCanRedo"
                data-testid="workspace-redo"
                @click="handleRedo"
              >
                重做
              </button>
            </div>
          </div>
          <div class="workspace__btn-group">
            <button
              type="button"
              class="workspace__btn workspace__btn--primary"
              :disabled="activePendingProposals.length === 0"
              data-testid="workspace-accept-all"
              @click="handleAcceptAll"
            >
              全部接受
            </button>
            <button
              type="button"
              class="workspace__btn"
              :disabled="activePendingProposals.length === 0"
              data-testid="workspace-reject-all"
              @click="handleRejectAll"
            >
              全部拒绝
            </button>
          </div>
        </section>

        <section class="workspace__panel">
          <div class="workspace__panel-head">
            <h2>引用目标选择器</h2>
            <button
              type="button"
              class="workspace__btn workspace__btn--xs"
              data-testid="workspace-clear-ref"
              @click="clearReference"
            >
              清除
            </button>
          </div>
          <div class="workspace__quick-grid">
            <button
              v-for="preset in currentRefPresets"
              :key="preset.label"
              type="button"
              class="workspace__chip"
              :class="{ 'workspace__chip--active': activeRefLabel === preset.label }"
              :data-testid="`workspace-ref-${preset.id}`"
              @click="pinReference(preset.label, preset.tool, preset.args)"
            >
              {{ preset.label }}
            </button>
          </div>
        </section>

        <section class="workspace__panel">
          <div class="workspace__panel-head">
            <h2>快捷 L1 Agent 动作</h2>
          </div>
          <div class="workspace__quick-grid">
            <button
              v-for="action in currentQuickActions"
              :key="action.id"
              type="button"
              class="workspace__btn workspace__btn--xs"
              :disabled="isRunningTool"
              :data-testid="`workspace-quick-${action.id}`"
              @click="runQuickAction(action)"
            >
              {{ action.label }}
            </button>
          </div>
        </section>

        <section class="workspace__panel">
          <div class="workspace__panel-head">
            <h2>工具 / 脚本控制台</h2>
          </div>
          <label class="workspace__field">
            <span>工具名称</span>
            <select v-model="selectedToolName" data-testid="workspace-tool-select" @change="applyToolTemplate">
              <option v-for="tool in activeToolDefinitions" :key="tool.name" :value="tool.name">
                {{ tool.name }}{{ tool.readOnly ? " (read)" : "" }}
              </option>
            </select>
          </label>
          <label class="workspace__field">
            <span>参数 JSON</span>
            <textarea
              v-model="toolArgsJson"
              rows="5"
              spellcheck="false"
              data-testid="workspace-tool-args"
            />
          </label>
          <button
            type="button"
            class="workspace__btn workspace__btn--primary"
            :disabled="isRunningTool || !selectedToolName"
            data-testid="workspace-run-tool"
            @click="runConsoleTool"
          >
            {{ isRunningTool ? "执行中…" : "执行 L1 Agent 工具" }}
          </button>
        </section>

        <section class="workspace__panel workspace__panel--scroll">
          <div class="workspace__panel-head">
            <h2>待审阅提案</h2>
          </div>
          <div v-if="activePendingProposals.length === 0" class="workspace__empty">
            暂无待审阅提案。执行任意修改类 Agent 工具后可在此处逐项接受或拒绝回滚。
          </div>
          <article
            v-for="proposal in activePendingProposals"
            :key="proposal.id"
            class="workspace__proposal"
            :data-testid="`workspace-proposal-${proposal.id}`"
          >
            <div class="workspace__proposal-summary">{{ proposal.summary }}</div>
            <div v-if="proposal.beforePreview || proposal.afterPreview" class="workspace__proposal-diff">
              <span class="workspace__diff-before">{{ proposal.beforePreview || "—" }}</span>
              <span>→</span>
              <span class="workspace__diff-after">{{ proposal.afterPreview || "—" }}</span>
            </div>
            <div class="workspace__btn-group">
              <button
                type="button"
                class="workspace__btn workspace__btn--xs workspace__btn--primary"
                data-testid="workspace-proposal-accept"
                @click="handleAcceptProposal(proposal.id)"
              >
                接受
              </button>
              <button
                type="button"
                class="workspace__btn workspace__btn--xs"
                data-testid="workspace-proposal-reject"
                @click="handleRejectProposal(proposal.id)"
              >
                拒绝
              </button>
            </div>
          </article>
        </section>

        <section
          class="workspace__panel workspace__bridge"
          :data-office-theme="isDark ? 'dark' : 'light'"
          data-testid="workspace-bridge-panel"
          aria-labelledby="workspace-bridge-heading"
        >
          <div class="workspace__bridge-head">
            <h2 id="workspace-bridge-heading" class="workspace__bridge-title">
              <button
                type="button"
                class="workspace__bridge-toggle"
                :aria-expanded="bridgePanelOpen"
                aria-controls="workspace-bridge-body"
                data-testid="bridge-panel-toggle"
                @click="bridgePanelOpen = !bridgePanelOpen"
              >
                <span>Agent Bridge / 内存交互</span>
                <span class="workspace__bridge-toggle-icon" aria-hidden="true">{{ bridgePanelOpen ? "−" : "+" }}</span>
              </button>
            </h2>
            <span
              class="workspace__bridge-badge"
              :class="{ 'workspace__bridge-badge--active': webMcpAvailable }"
              data-testid="bridge-webmcp-badge"
            >
              {{ webMcpAvailable ? "WebMCP Ready" : "WebMCP N/A" }}
            </span>
          </div>

          <div v-if="bridgePanelOpen" id="workspace-bridge-body" class="workspace__bridge-body">
            <div class="workspace__bridge-section">
              <div class="workspace__bridge-row">
                <span class="workspace__bridge-label">已挂载与后台内存会话 ({{ bridgeSessions.length }})</span>
                <label class="workspace__bridge-upload">
                  <span>后台内存打开</span>
                  <input
                    type="file"
                    :accept="ALL_FORMATS_ACCEPT"
                    data-testid="bridge-headless-open-input"
                    @change="onBridgeHeadlessOpen"
                  />
                </label>
              </div>
              <div v-if="bridgeSessions.length === 0" class="workspace__bridge-hint">
                暂无活动会话。切换格式或通过“后台内存打开”加载无头文档。
              </div>
              <ul v-else class="workspace__bridge-sessions" aria-label="Agent Bridge sessions">
                <li
                  v-for="item in bridgeSessions"
                  :key="item.id"
                  class="workspace__bridge-session-item"
                  :data-testid="`bridge-session-${item.id}`"
                >
                  <div class="workspace__bridge-session-meta">
                    <span class="workspace__bridge-session-title">{{ item.label }}</span>
                    <span class="workspace__bridge-session-sub">
                      {{ item.format.toUpperCase() }} · {{ item.attached ? "UI Attached" : "Headless" }}
                    </span>
                  </div>
                  <button
                    v-if="!item.attached"
                    type="button"
                    class="workspace__bridge-btn workspace__bridge-btn--xs"
                    :aria-label="`关闭后台会话 ${item.label}`"
                    @click="closeHeadlessSession(item.id)"
                  >
                    关闭
                  </button>
                </li>
              </ul>
            </div>

            <div class="workspace__bridge-section">
              <span class="workspace__bridge-label">工具 Schema 预览</span>
              <div
                class="workspace__bridge-tabs"
                role="tablist"
                aria-label="工具 Schema 格式"
              >
                <button
                  v-for="tab in bridgeSchemaTabs"
                  :key="tab.id"
                  type="button"
                  role="tab"
                  :aria-selected="bridgeSchemaFormat === tab.id"
                  class="workspace__bridge-tab"
                  :class="{ 'workspace__bridge-tab--active': bridgeSchemaFormat === tab.id }"
                  :data-testid="`bridge-schema-tab-${tab.id}`"
                  @click="bridgeSchemaFormat = tab.id"
                >
                  {{ tab.label }}
                </button>
              </div>
              <pre
                tabindex="0"
                role="region"
                aria-label="工具 Schema JSON 预览"
                class="workspace__bridge-pre"
                data-testid="bridge-schema-preview"
              >{{ bridgeSchemaPreview }}</pre>
            </div>

            <div class="workspace__bridge-section">
              <div class="workspace__bridge-row">
                <label class="workspace__bridge-label" for="bridge-rpc-input">JSON-RPC / MCP 请求</label>
              </div>
              <div class="workspace__bridge-actions" role="group" aria-label="RPC 快捷预设">
                <button
                  v-for="preset in bridgeRpcPresets"
                  :key="preset.id"
                  type="button"
                  class="workspace__bridge-btn workspace__bridge-btn--xs"
                  :data-testid="`bridge-preset-${preset.id}`"
                  @click="setBridgeRpcPreset(preset.id)"
                >
                  {{ preset.label }}
                </button>
              </div>
              <textarea
                id="bridge-rpc-input"
                v-model="bridgeRpcInput"
                class="workspace__bridge-textarea"
                rows="5"
                spellcheck="false"
                data-testid="bridge-rpc-input"
              />
              <button
                type="button"
                class="workspace__bridge-btn workspace__bridge-btn--primary"
                :disabled="isRunningBridgeRpc"
                data-testid="bridge-rpc-run"
                @click="runBridgeRpc"
              >
                {{ isRunningBridgeRpc ? "执行中…" : "执行 RPC" }}
              </button>
              <div v-if="previewDataUrl" class="workspace__bridge-preview" data-testid="bridge-preview-container">
                <div class="workspace__bridge-row">
                  <span class="workspace__bridge-hint">{{ previewMetaLabel }}</span>
                  <button
                    type="button"
                    class="workspace__bridge-btn workspace__bridge-btn--xs"
                    data-testid="bridge-preview-clear"
                    @click="clearPreviewCapture"
                  >
                    清除预览
                  </button>
                </div>
                <img
                  :src="previewDataUrl"
                  alt="文档预览截图"
                  class="workspace__bridge-preview-img"
                  data-testid="bridge-preview-image"
                />
              </div>
              <pre
                tabindex="0"
                role="region"
                aria-label="JSON-RPC / MCP 响应"
                class="workspace__bridge-pre"
                data-testid="bridge-rpc-output"
              >{{ bridgeRpcOutput || "等待执行 RPC 请求…" }}</pre>
            </div>

            <div class="workspace__bridge-section">
              <label class="workspace__bridge-switch">
                <input
                  v-model="globalHandleEnabled"
                  type="checkbox"
                  data-testid="bridge-global-toggle"
                  @change="onToggleGlobalHandle"
                />
                <span>挂载全局句柄 <code>window.__AGENTIC_OFFICE__</code>（默认关闭）</span>
              </label>
              <div class="workspace__bridge-hint" data-testid="bridge-global-status">
                当前状态：{{ globalHandleEnabled ? "已挂载（仅当前页生命周期）" : "未挂载" }}
              </div>
            </div>
          </div>
        </section>

        <section class="workspace__panel">
          <div class="workspace__panel-head">
            <h2>持久化与字节往返验证</h2>
          </div>
          <div class="workspace__btn-group">
            <button
              type="button"
              class="workspace__btn"
              :disabled="isRunningTool"
              data-testid="workspace-save-local"
              @click="handleSaveLocal"
            >
              Save to Local
            </button>
            <button
              type="button"
              class="workspace__btn workspace__btn--primary"
              :disabled="isRunningTool"
              data-testid="workspace-reload-saved"
              @click="handleReloadSavedBytes"
            >
              Reload Saved Bytes
            </button>
          </div>
          <div v-if="lastToolOutput" class="workspace__log" data-testid="workspace-tool-output">
            <pre>{{ lastToolOutput }}</pre>
          </div>
        </section>
      </aside>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, defineAsyncComponent, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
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
import { createDemoOfdSampleBytes } from "../lib/demo-ofd-sample"
import { readDemoTheme } from "../lib/demo-visual-settings"

// Lazy-load OFD editor so /agent-workspace adds 0 KB to the initial bundle.
const OfdEditor = defineAsyncComponent(() =>
  import("@arcships/vue-ofd").then((mod) => mod.OfdEditor),
)

// Bonus bugfix: configure DOCX WASM source before any parse/serialize call.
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

const officeMessages = computed(() => resolveOfficeMessages("zh-CN"))

interface QuickAction {
  id: string
  label: string
  tool: string
  args: Record<string, unknown>
}

interface RefPreset {
  id: string
  label: string
  tool: string
  args: Record<string, unknown>
}

const DEFAULT_SAMPLES: Record<OfficeFormat, { path: string; name: string; accept: string }> = {
  docx: {
    path: "/samples/invoice-table.docx",
    name: "invoice-table.docx",
    accept: ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  },
  xlsx: {
    path: "/samples/sales-table.xlsx",
    name: "sales-table.xlsx",
    accept: ".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  },
  pptx: {
    path: "/samples/deck-structure.pptx",
    name: "deck-structure.pptx",
    accept: ".pptx,.pptm,application/vnd.openxmlformats-officedocument.presentationml.presentation",
  },
  pdf: {
    path: "/samples/pdf-acroform-annotations.pdf",
    name: "pdf-acroform-annotations.pdf",
    accept: ".pdf,.pages,.numbers,.key,application/pdf",
  },
  ofd: {
    path: "",
    name: "demo-sample.ofd",
    accept: ".ofd,application/ofd,application/vnd.ofd",
  },
}

const formatTabs: Array<{ id: OfficeFormat; label: string }> = [
  { id: "docx", label: "DOCX" },
  { id: "xlsx", label: "XLSX" },
  { id: "pptx", label: "PPTX" },
  { id: "pdf", label: "PDF" },
  { id: "ofd", label: "OFD" },
]

const REF_PRESETS: Record<OfficeFormat, RefPreset[]> = {
  docx: [
    { id: "p0", label: "Paragraph #0", tool: "replace_paragraph_text", args: { nodeIndex: 0, text: "[Agent Revised] Invoice Summary" } },
    { id: "t0", label: "Table #0", tool: "read_table", args: { tableIndex: 0 } },
  ],
  xlsx: [
    { id: "a1d5", label: "Range A1:D5", tool: "read_range", args: { range: "A1:D5" } },
    { id: "f2", label: "Cell F2", tool: "write_cells", args: { cells: [{ cell: "F2", value: "=SUM(B2:B5)" }] } },
  ],
  pptx: [
    { id: "slide1", label: "Slide 1", tool: "read_slide", args: { slideIndex: 0 } },
    { id: "audit", label: "Deck Audit", tool: "audit_layout", args: {} },
  ],
  pdf: [
    { id: "p1", label: "Page 1 Text", tool: "read_page_text", args: { pageIndex: 0 } },
    { id: "fields", label: "Form Fields", tool: "list_form_fields", args: {} },
  ],
  ofd: [
    { id: "tags", label: "Tags & Seals", tool: "read_ofd_outline_and_tags", args: {} },
    { id: "p1", label: "Page 1 Text", tool: "read_ofd_page_text", args: { pageIndex: 0 } },
  ],
}

const QUICK_ACTIONS: Record<OfficeFormat, QuickAction[]> = {
  docx: [
    { id: "outline", label: "读取大纲", tool: "read_document_outline", args: {} },
    { id: "read-p0", label: "读取段落 0", tool: "read_paragraphs", args: { startIndex: 0, count: 3 } },
    { id: "replace-p0", label: "修订段落 0", tool: "replace_paragraph_text", args: { nodeIndex: 0, text: "Updated by Agent Workspace" } },
    { id: "format-bold", label: "加粗段落 0", tool: "format_text_range", args: { nodeIndex: 0, bold: true } },
    { id: "comment", label: "添加批注", tool: "add_comment", args: { nodeIndex: 0, text: "Please double-check totals." } },
    { id: "insert-p", label: "插入段落", tool: "insert_paragraph", args: { afterNodeIndex: 0, text: "Inserted note from L1 Agent." } },
  ],
  xlsx: [
    { id: "summary", label: "工作簿摘要", tool: "read_workbook_summary", args: {} },
    { id: "read-a1", label: "读取 A1:D5", tool: "read_range", args: { range: "A1:D5" } },
    { id: "write-formula", label: "写入公式", tool: "write_cells", args: { cells: [{ cell: "G1", value: "Agent Total" }, { cell: "G2", formula: "=SUM(B2:B5)" }] } },
    { id: "format-hdr", label: "表头加粗", tool: "format_range", args: { range: "G1:G1", bold: true } },
    { id: "freeze", label: "冻结首行", tool: "set_freeze_panes", args: { row: 1, col: 0 } },
    { id: "comment", label: "添加批注", tool: "add_comment", args: { cell: "G2", text: "Auto-computed by Agent" } },
  ],
  pptx: [
    { id: "outline", label: "读取大纲", tool: "read_deck_outline", args: {} },
    { id: "audit", label: "布局审计", tool: "audit_layout", args: {} },
    { id: "add-slide", label: "新增幻灯片", tool: "add_slide", args: { backgroundColor: "#F8FAFC", speakerNotes: "Added by Agent Workspace" } },
    { id: "add-text", label: "添加文本框", tool: "add_textbox", args: { slideId: "", text: "Key Highlight: +24% YoY", box: { x: 762000, y: 1524000, width: 4572000, height: 914400 }, fontSize: 24, bold: true } },
    {
      id: "land-pages",
      label: "生成 2 页",
      tool: "land_generated_pages",
      args: {
        pages: [
          {
            elements: [
              { type: "textbox", text: "Agenda", box: { x: 609600, y: 457200, width: 7924800, height: 685800 }, fontSize: 32, bold: true, role: "title" },
              { type: "textbox", text: "Context · Metrics · Next steps", box: { x: 609600, y: 1371600, width: 7924800, height: 1371600 }, fontSize: 18 },
            ],
          },
          {
            elements: [
              { type: "textbox", text: "Metrics", box: { x: 609600, y: 457200, width: 7924800, height: 685800 }, fontSize: 32, bold: true, role: "title" },
              { type: "textbox", text: "500/500 readable · Zero eval sandbox", box: { x: 609600, y: 1371600, width: 7924800, height: 1371600 }, fontSize: 18 },
            ],
          },
        ],
      },
    },
    { id: "script", label: "运行布局脚本", tool: "run_layout_script", args: { slideId: "", script: "const els = findElements({}); if (els.length > 0) { moveBy(els[0].id, 0, 0); }" } },
  ],
  pdf: [
    { id: "outline", label: "读取大纲", tool: "read_pdf_outline", args: {} },
    { id: "fields", label: "读取表单域", tool: "list_form_fields", args: {} },
    { id: "annots", label: "列出批注", tool: "list_annotations", args: { pageIndex: 0 } },
    { id: "comment", label: "添加审阅注记", tool: "add_review_comment", args: { pageIndex: 0, x: 72, y: 72, contents: "Agent review note" } },
    { id: "freetext", label: "添加文本框", tool: "insert_free_text", args: { pageIndex: 0, rect: { x: 72, y: 110, width: 220, height: 34 }, contents: "Approved in workspace" } },
    { id: "redact", label: "标记脱敏", tool: "mark_redaction", args: { pageIndex: 0, rect: { x: 72, y: 160, width: 140, height: 22 }, overlayText: "REDACTED" } },
  ],
  ofd: [
    { id: "tags", label: "读取标引与印章", tool: "read_ofd_outline_and_tags", args: {} },
    { id: "read-p0", label: "读取第 1 页", tool: "read_ofd_page_text", args: { pageIndex: 0 } },
    { id: "highlight", label: "高亮区域", tool: "highlight_ofd_region", args: { pageIndex: 0, x: 20, y: 24, width: 64, height: 10, remark: "Agent highlight" } },
    { id: "comment", label: "添加批注", tool: "add_ofd_comment", args: { pageIndex: 0, x: 110, y: 28, remark: "Agent review comment" } },
  ],
}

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
const statusMessage = ref("正在初始化工作台…")
const activeRefLabel = ref("未选择")
const selectedToolName = ref("")
const toolArgsJson = ref("{}")
const lastToolOutput = ref("")
const isRunningTool = ref(false)
const lastSavedInfo = ref<{ byteLength: number; hash: string } | null>(null)
const stateTick = ref(0)
const formatErrorBanner = ref<{ code: string; message: string } | null>(null)
const formatLoadFailed = ref(false)
const lastErrorFileName = ref("")
const isLoadingDocument = ref(false)
const uploadedSourceFormat = ref<string | null>(null)
const uploadedIsLegacy = ref(false)
let activeLoadSeq = 0

// Agent Bridge / Headless in-memory runtime state
type BridgeSchemaFormat = "native" | "openai" | "anthropic" | "gemini" | "mcp"
interface BridgeSessionView {
  id: string
  format: string
  label: string
  attached: boolean
}

const bridgeSchemaTabs: Array<{ id: BridgeSchemaFormat; label: string }> = [
  { id: "native", label: "Native" },
  { id: "openai", label: "OpenAI" },
  { id: "anthropic", label: "Anthropic" },
  { id: "gemini", label: "Gemini" },
  { id: "mcp", label: "MCP" },
]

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
const previewMetaLabel = ref("预览截图")
const globalHandleEnabled = ref(false)

type BridgeRpcPresetId =
  | "sessions"
  | "mcp"
  | "createDocument"
  | "query"
  | "mutate"
  | "mergeTemplate"
  | "extractContent"
  | "validate"
  | "capturePreview"
  | "describe"
  | "rawListParts"
  | "rawGet"

const bridgeRpcPresets: Array<{ id: BridgeRpcPresetId; label: string }> = [
  { id: "sessions", label: "listSessions" },
  { id: "mcp", label: "MCP tools/list" },
  { id: "createDocument", label: "createDocument" },
  { id: "query", label: "query" },
  { id: "mutate", label: "mutate" },
  { id: "mergeTemplate", label: "mergeTemplate" },
  { id: "extractContent", label: "extractContent" },
  { id: "validate", label: "validate" },
  { id: "capturePreview", label: "capturePreview" },
  { id: "describe", label: "describe" },
  { id: "rawListParts", label: "rawListParts" },
  { id: "rawGet", label: "rawGet" },
]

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

// 1x1 transparent PNG fallback when canvas 2D context is unavailable (e.g. headless DOM tests).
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
  previewMetaLabel.value = "预览截图"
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
    if (!ctx) {
      return { ...emptyFallback, boxes }
    }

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
        // Ignore tainted or unrenderable canvas elements and fall back to box wireframe.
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
    return {
      width,
      height,
      mimeType: "image/png",
      base64,
      boxes,
    }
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
const ofdMountKey = ref(0)
const ofdSource = shallowRef<Uint8Array | null>(null)
const ofdFileName = ref(DEFAULT_SAMPLES.ofd.name)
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
const currentRefPresets = computed(() => REF_PRESETS[activeFormat.value])
const currentQuickActions = computed(() => QUICK_ACTIONS[activeFormat.value])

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

const activePendingProposals = computed<readonly OfficeEditProposal[]>(() => activeSessionState.value.pendingProposals)
const activeCanUndo = computed(() => activeSessionState.value.canUndo)
const activeCanRedo = computed(() => activeSessionState.value.canRedo)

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
    ? `预览 ${w}×${h} · ${boxCount} boxes`
    : "预览截图"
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
    statusMessage.value = `后台内存已打开：${file.name} (${id})`
    bridgeRpcOutput.value = JSON.stringify(
      {
        opened: true,
        id,
        fileName: file.name,
        byteLength: bytes.byteLength,
      },
      null,
      2,
    )
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    statusMessage.value = `后台内存打开失败：${message}`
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
    statusMessage.value = `已关闭后台会话：${sessionId}`
  } catch (error) {
    statusMessage.value = `关闭后台会话失败：${error instanceof Error ? error.message : String(error)}`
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
    statusMessage.value = "已挂载全局句柄 window.__AGENTIC_OFFICE__"
  } else {
    globalHandleDisposable?.dispose()
    globalHandleDisposable = null
    statusMessage.value = "已卸载全局句柄 window.__AGENTIC_OFFICE__"
  }
}

function syncToolSelection(): void {
  const tools = activeToolDefinitions.value
  if (tools.length === 0) return
  if (!tools.some((t) => t.name === selectedToolName.value)) {
    const firstQuick = QUICK_ACTIONS[activeFormat.value][0]
    selectedToolName.value = firstQuick?.tool ?? tools[0].name
    toolArgsJson.value = JSON.stringify(firstQuick?.args ?? {}, null, 2)
  }
}

function applyToolTemplate(): void {
  const match = QUICK_ACTIONS[activeFormat.value].find((a) => a.tool === selectedToolName.value)
  const templateArgs = match ? resolveActionArgs(match.tool, match.args) : resolveActionArgs(selectedToolName.value, {})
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
  statusMessage.value = `正在加载示例 ${DEFAULT_SAMPLES[format].name}…`
  try {
    const bytes = format === "ofd"
      ? createDemoOfdSampleBytes()
      : await fetchSampleBytes(format)
    if (seq !== activeLoadSeq) return
    await loadBytesIntoFormat(format, bytes, DEFAULT_SAMPLES[format].name)
    if (seq !== activeLoadSeq) return
    loadedFormats.add(format)
    activeFormat.value = format
    statusMessage.value = `已就绪：${DEFAULT_SAMPLES[format].name}`
  } catch (error) {
    if (seq !== activeLoadSeq) return
    formatLoadFailed.value = true
    lastErrorFileName.value = DEFAULT_SAMPLES[format].name
    statusMessage.value = `加载失败：${error instanceof Error ? error.message : String(error)}`
  } finally {
    if (seq === activeLoadSeq) {
      isLoadingDocument.value = false
      setTimeout(resubscribeActiveSession, 50)
    }
  }
}

function resetTransientWorkspaceState(): void {
  activeRefLabel.value = "未选择"
  lastSavedInfo.value = null
  lastToolOutput.value = ""
  selectedToolName.value = ""
  formatErrorBanner.value = null
  formatLoadFailed.value = false
  lastErrorFileName.value = ""
  uploadedSourceFormat.value = null
  uploadedIsLegacy.value = false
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

    // For Apple iWork packages (.pages/.numbers/.key), extract QuickLook/Preview.pdf lazily.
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
    statusMessage.value = `已打开本地文件 ${file.name}（${bytes.byteLength} 字节 · ${sourceFmt.toUpperCase()} → ${targetFormat.toUpperCase()}）`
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
      statusMessage.value = `打开失败：${msg}`
    }
  } finally {
    if (seq === activeLoadSeq) {
      isLoadingDocument.value = false
    }
    input.value = ""
  }
}

function pinReference(label: string, tool: string, args: Record<string, unknown>): void {
  activeRefLabel.value = label
  selectedToolName.value = tool
  toolArgsJson.value = JSON.stringify(args, null, 2)
  statusMessage.value = `已固定引用目标：${label}`
}

function clearReference(): void {
  activeRefLabel.value = "未选择"
}

async function executeTool(tool: string, args: Record<string, unknown>): Promise<void> {
  const session = getActiveSession()
  if (!session) {
    statusMessage.value = "当前编辑器尚未就绪"
    return
  }
  isRunningTool.value = true
  try {
    const result = await session.applyAgentTransaction(
      { calls: [{ tool, args }], description: `Workspace: ${tool}` },
      { mode: applyMode.value, author: "Agent" },
    )
    lastToolOutput.value = JSON.stringify(result, null, 2)
    const first = result.results[0]
    if (first?.ok) {
      const pendingProposals = result.proposals.filter((proposal) => proposal.status === "pending")
      statusMessage.value = applyMode.value === "review" && pendingProposals.length > 0
        ? `${tool} 已生成 ${pendingProposals.length} 条待审阅提案`
        : `${tool} 执行成功（${applyMode.value}）`
    } else {
      statusMessage.value = `${tool} 失败：${first?.error ?? "unknown error"}`
    }
    stateTick.value += 1
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    statusMessage.value = `工具异常：${message}`
    lastToolOutput.value = JSON.stringify({ ok: false, error: message }, null, 2)
  } finally {
    isRunningTool.value = false
  }
}

function resolveActionArgs(tool: string, baseArgs: Record<string, unknown>): Record<string, unknown> {
  const args = JSON.parse(JSON.stringify(baseArgs)) as Record<string, unknown>
  if (activeFormat.value === "pptx" && (tool === "add_textbox" || tool === "add_shape" || tool === "add_table" || tool === "run_layout_script")) {
    const activeSlideId =
      pptxEditorRef.value?.editor.activeSlide.value?.id ??
      pptxEditorRef.value?.getDeck().slides[0]?.id
    if (activeSlideId && !args.slideId) {
      args.slideId = activeSlideId
    }
  }
  return args
}

function runQuickAction(action: QuickAction): void {
  const resolvedArgs = resolveActionArgs(action.tool, action.args)
  selectedToolName.value = action.tool
  toolArgsJson.value = JSON.stringify(resolvedArgs, null, 2)
  void executeTool(action.tool, resolvedArgs)
}

function runConsoleTool(): void {
  try {
    const parsed = JSON.parse(toolArgsJson.value || "{}")
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new Error("参数必须是 JSON 对象")
    }
    const resolvedArgs = resolveActionArgs(selectedToolName.value, parsed as Record<string, unknown>)
    toolArgsJson.value = JSON.stringify(resolvedArgs, null, 2)
    void executeTool(selectedToolName.value, resolvedArgs)
  } catch (error) {
    statusMessage.value = `JSON 解析失败：${error instanceof Error ? error.message : String(error)}`
  }
}

function handleAcceptProposal(proposalId: string): void {
  const ok = getActiveSession()?.acceptProposal(proposalId)
  statusMessage.value = ok ? `已接受提案 ${proposalId}` : `无法接受提案 ${proposalId}`
  stateTick.value += 1
}

function handleRejectProposal(proposalId: string): void {
  const ok = getActiveSession()?.rejectProposal(proposalId)
  statusMessage.value = ok ? `已拒绝并回滚提案 ${proposalId}` : `无法拒绝提案 ${proposalId}`
  stateTick.value += 1
}

function handleAcceptAll(): void {
  const count = getActiveSession()?.acceptAllProposals() ?? 0
  statusMessage.value = `已接受 ${count} 条提案`
  stateTick.value += 1
}

function handleRejectAll(): void {
  const count = getActiveSession()?.rejectAllProposals() ?? 0
  statusMessage.value = `已拒绝并回滚 ${count} 条提案`
  stateTick.value += 1
}

function handleUndo(): void {
  const ok = getActiveSession()?.undo()
  statusMessage.value = ok ? "已撤销" : "没有可撤销的操作"
  stateTick.value += 1
}

function handleRedo(): void {
  const ok = getActiveSession()?.redo()
  statusMessage.value = ok ? "已重做" : "没有可重做的操作"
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
    statusMessage.value = `已保存 ${res.fileName}（${res.byteLength} bytes, ${res.method}）`
  } catch (error) {
    statusMessage.value = `保存失败：${error instanceof Error ? error.message : String(error)}`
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
    statusMessage.value = `已重新加载保存后的字节（${bytes.byteLength} bytes · sha256:${hash}）`
    setTimeout(resubscribeActiveSession, 80)
  } catch (error) {
    statusMessage.value = `往返验证失败：${error instanceof Error ? error.message : String(error)}`
  } finally {
    isRunningTool.value = false
  }
}

function onPptxSave(result: { method: string; byteLength: number; fileName: string }): void {
  statusMessage.value = `PPTX 已导出 ${result.fileName}（${result.byteLength} bytes, ${result.method}）`
}

function onChildError(error: Error): void {
  statusMessage.value = `错误：${error.message}`
}

function onPdfLoaded(info: { numPages: number }): void {
  statusMessage.value = `PDF 已就绪（${info.numPages} 页）`
  resubscribeActiveSession()
}

function onPdfError(message: string): void {
  statusMessage.value = `PDF 加载失败：${message}`
}

function onOfdLoaded(doc: { pages: readonly unknown[] }): void {
  statusMessage.value = `OFD 已就绪（${doc.pages.length} 页）`
  resubscribeActiveSession()
}

function onOfdSessionChange(session: OfficeEditableSession<"ofd"> | null): void {
  ofdSession.value = session
  if (activeFormat.value === "ofd") resubscribeActiveSession()
}

async function handleExportOfdAsPdf(): Promise<void> {
  const pdfBytes = ofdEditorRef.value?.exportOfdAsPdf?.()
  if (!pdfBytes || pdfBytes.byteLength === 0) {
    statusMessage.value = "当前 OFD 文档尚未就绪，无法导出 PDF"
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
  statusMessage.value = `已导出 PDF（${pdfBytes.byteLength} bytes · sha256:${hash}）`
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
  void ensureFormatLoaded("docx")
})

onBeforeUnmount(() => {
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
.workspace {
  display: flex;
  flex: 1;
  flex-direction: column;
  gap: 6px;
  height: calc(100dvh - 44px);
  max-height: calc(100dvh - 44px);
  min-height: 540px;
  overflow: hidden;
  padding: 6px 12px 10px;
}

.workspace__header {
  align-items: center;
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-lg);
  display: flex;
  flex-wrap: wrap;
  gap: 6px 16px;
  justify-content: space-between;
  padding: 6px 10px;
}

.workspace__title h1 {
  font-size: 14px;
  font-weight: 650;
  letter-spacing: -0.01em;
  margin: 0 0 1px;
}

.workspace__title p {
  color: var(--muted-foreground);
  font-size: 11px;
  margin: 0;
}

.workspace__header-actions {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}

.workspace__tabs {
  background: var(--muted);
  border: 0.5px solid var(--border);
  border-radius: 999px;
  display: inline-flex;
  gap: 2px;
  padding: 2px;
}

.workspace__tab {
  background: transparent;
  border: 0;
  border-radius: 999px;
  color: var(--muted-foreground);
  cursor: pointer;
  font: inherit;
  font-size: 12px;
  font-weight: 500;
  padding: 3px 11px;
  transition: background-color 140ms ease, color 140ms ease, box-shadow 140ms ease;
}

.workspace__tab:hover {
  color: var(--foreground);
}

.workspace__tab--active {
  background: var(--background);
  box-shadow: var(--shadow-sm);
  color: var(--foreground);
  font-weight: 600;
}

.workspace__upload {
  background: var(--background);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  box-shadow: var(--shadow-sm);
  color: var(--foreground);
  cursor: pointer;
  font-size: 12px;
  font-weight: 500;
  padding: 4px 10px;
}

.workspace__upload:hover {
  background: var(--accent);
}

.workspace__upload input {
  display: none;
}

.workspace__status-strip {
  align-items: center;
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  color: var(--muted-foreground);
  display: flex;
  flex-wrap: wrap;
  font-size: 11px;
  gap: 6px 14px;
  padding: 4px 10px;
}

.workspace__status-strip code {
  background: var(--background);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-sm);
  color: var(--foreground);
  padding: 1px 5px;
}

.workspace__ref-chip {
  color: var(--foreground);
  margin-left: auto;
}

.workspace__body {
  display: grid;
  flex: 1;
  gap: 8px;
  grid-template-columns: minmax(0, 1fr) 332px;
  min-height: 0;
  overflow: hidden;
}

.workspace__canvas {
  border: 0.5px solid var(--border);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-sm);
  min-height: 0;
  min-width: 0;
  overflow: hidden;
}

/* Keep canvas-level proposal highlights unobtrusive and prevent adjacent
   floating cards from overlapping each other or covering slide/cell text.
   Full proposal details & Accept/Reject buttons stay always visible in the
   sidebar list, and expand inline when hovering or focusing a highlight. */
.workspace__canvas :deep(.xlsx-proposal-overlay__box) {
  z-index: 1;
}
.workspace__canvas :deep(.xlsx-proposal-overlay__box:hover),
.workspace__canvas :deep(.xlsx-proposal-overlay__box:focus-within) {
  z-index: 40;
}
.workspace__canvas :deep(.xlsx-proposal-overlay__card) {
  opacity: 0;
  pointer-events: none;
  transition: opacity 0.14s ease;
  z-index: 41;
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
  transition: opacity 0.14s ease;
  z-index: 40;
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

.workspace__alert {
  align-items: center;
  border-radius: var(--radius);
  display: flex;
  flex-wrap: wrap;
  font-size: 12px;
  gap: 8px 12px;
  padding: 8px 12px;
}

.workspace__alert--error {
  background: #fef2f2;
  border: 1px solid #dc2626;
  color: #991b1b;
}

:global(:root[data-theme="dark"]) .workspace__alert--error {
  background: #450a0a;
  border-color: #f87171;
  color: #fecaca;
}

.workspace__alert--legacy {
  background: #fef3c7;
  border: 1px solid #d97706;
  color: #78350f;
}

:global(:root[data-theme="dark"]) .workspace__alert--legacy {
  background: #451a03;
  border-color: #f59e0b;
  color: #fde68a;
}

.workspace__loading {
  align-items: center;
  color: var(--muted-foreground);
  display: flex;
  height: 100%;
  justify-content: center;
}

.workspace__sidebar {
  display: flex;
  flex-direction: column;
  gap: 8px;
  min-height: 0;
  overflow-x: hidden;
  overflow-y: auto;
  padding-right: 4px;
}

.workspace__panel {
  background: var(--card);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-sm);
  display: flex;
  flex: 0 0 auto;
  flex-direction: column;
  gap: 8px;
  padding: 10px;
}

.workspace__panel--scroll {
  flex: 0 0 auto;
  max-height: 320px;
  min-height: 110px;
  overflow: auto;
}

.workspace__panel-head {
  align-items: center;
  display: flex;
  gap: 8px;
  justify-content: space-between;
}

.workspace__panel-head h2 {
  font-size: 12px;
  font-weight: 650;
  letter-spacing: -0.01em;
  margin: 0;
}

.workspace__badge {
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: 999px;
  color: var(--muted-foreground);
  font-size: 11px;
  font-weight: 600;
  padding: 2px 8px;
}

.workspace__mode-row {
  align-items: flex-end;
  display: flex;
  gap: 8px;
  justify-content: space-between;
}

.workspace__mode-row label,
.workspace__field {
  display: flex;
  flex-direction: column;
  font-size: 11px;
  gap: 4px;
  color: var(--muted-foreground);
}

.workspace__field select,
.workspace__field textarea,
.workspace__mode-row select {
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  color: var(--foreground);
  font: inherit;
  font-size: 12px;
  padding: 4px 7px;
}

.workspace__field textarea {
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  resize: vertical;
}

.workspace__btn-group {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}

.workspace__quick-grid {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}

.workspace__btn,
.workspace__chip {
  background: var(--background);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  box-shadow: var(--shadow-sm);
  color: var(--foreground);
  cursor: pointer;
  font: inherit;
  font-size: 12px;
  font-weight: 500;
  padding: 4px 10px;
}

.workspace__btn:hover:not(:disabled),
.workspace__chip:hover {
  background: var(--accent);
}

.workspace__btn:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.workspace__btn--xs,
.workspace__chip {
  font-size: 11px;
  padding: 3px 8px;
}

.workspace__btn--primary {
  background: var(--secondary);
  border-color: var(--ring);
  color: var(--foreground);
  font-weight: 600;
}

.workspace__chip--active {
  background: var(--secondary);
  border-color: var(--ring);
  color: var(--foreground);
  font-weight: 600;
}

.workspace__empty {
  color: var(--muted-foreground);
  font-size: 12px;
  line-height: 1.45;
}

.workspace__proposal {
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  display: flex;
  flex-direction: column;
  gap: 5px;
  padding: 8px;
}

.workspace__proposal-summary {
  font-size: 12px;
  font-weight: 600;
}

.workspace__proposal-diff {
  display: flex;
  flex-wrap: wrap;
  font-size: 11px;
  gap: 4px;
}

.workspace__diff-before {
  color: var(--muted-foreground);
  text-decoration: line-through;
}

.workspace__diff-after {
  color: var(--foreground);
  font-weight: 600;
}

.workspace__log {
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  max-height: 120px;
  overflow: auto;
  padding: 6px;
}

.workspace__log pre {
  font-size: 11px;
  margin: 0;
  white-space: pre-wrap;
  word-break: break-word;
}

.workspace__bridge {
  background: var(--office-card);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-md);
  color: var(--office-card-foreground);
  gap: var(--office-control-gap);
}

.workspace__bridge-head {
  align-items: center;
  display: flex;
  gap: var(--office-control-gap);
  justify-content: space-between;
}

.workspace__bridge-title {
  flex: 1 1 auto;
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
  margin: 0;
  min-width: 0;
}

.workspace__bridge-toggle {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: var(--office-radius-sm);
  color: var(--office-foreground);
  cursor: pointer;
  display: flex;
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 600;
  gap: var(--office-control-gap);
  justify-content: space-between;
  line-height: var(--office-leading-xs);
  padding: 0.25rem 0.5rem;
  text-align: left;
  width: 100%;
}

.workspace__bridge-toggle-icon {
  align-items: center;
  display: inline-flex;
  flex: 0 0 auto;
  height: 1.25rem;
  justify-content: center;
  line-height: 1;
  width: 1.25rem;
}

.workspace__bridge-toggle:hover {
  background: var(--office-accent);
}

.workspace__bridge-toggle:focus-visible,
.workspace__bridge-btn:focus-visible,
.workspace__bridge-tab:focus-visible,
.workspace__bridge-textarea:focus-visible,
.workspace__bridge-pre:focus-visible,
.workspace__bridge-upload:focus-within {
  outline: var(--office-ring-width) solid var(--office-ring);
  outline-offset: var(--office-ring-offset-width);
}

.workspace__bridge-badge {
  background: var(--office-surface);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-full);
  color: var(--office-surface-foreground);
  flex: 0 0 auto;
  font-size: var(--office-text-xs);
  font-weight: 600;
  line-height: var(--office-leading-xs);
  padding: 0.125rem 0.5rem;
  white-space: nowrap;
}

.workspace__bridge-badge--active {
  background: var(--office-accent);
  border-color: var(--office-border);
  color: var(--office-foreground);
}

.workspace__bridge-body {
  display: flex;
  flex-direction: column;
  gap: 0.75rem;
}

.workspace__bridge-section {
  border-top: var(--office-border-width) solid var(--office-border);
  display: flex;
  flex-direction: column;
  gap: 0.375rem;
  padding-top: 0.625rem;
}

.workspace__bridge-row {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  gap: 0.375rem;
  justify-content: space-between;
}

.workspace__bridge-actions {
  display: flex;
  flex-wrap: wrap;
  gap: 0.25rem;
}

.workspace__bridge-label {
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
  line-height: var(--office-leading-xs);
}

.workspace__bridge-hint {
  color: var(--office-surface-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
}

.workspace__bridge-upload {
  background: var(--office-background);
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-sm);
  color: var(--office-foreground);
  cursor: pointer;
  display: inline-flex;
  font-size: var(--office-text-xs);
  font-weight: 500;
  line-height: var(--office-leading-xs);
  padding: 0.25rem 0.5rem;
  position: relative;
}

.workspace__bridge-upload:hover {
  background: var(--office-accent);
}

.workspace__bridge-upload input {
  height: 100%;
  inset: 0;
  opacity: 0;
  position: absolute;
  width: 100%;
}

.workspace__bridge-sessions {
  display: flex;
  flex-direction: column;
  gap: 0.375rem;
  list-style: none;
  margin: 0;
  padding: 0;
}

.workspace__bridge-session-item {
  align-items: center;
  background: var(--office-surface);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  display: flex;
  gap: 0.5rem;
  justify-content: space-between;
  padding: 0.375rem 0.5rem;
}

.workspace__bridge-session-meta {
  display: flex;
  flex-direction: column;
  min-width: 0;
}

.workspace__bridge-session-title {
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
  line-height: var(--office-leading-xs);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.workspace__bridge-session-sub {
  color: var(--office-surface-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
}

.workspace__bridge-tabs {
  background: var(--office-surface);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  display: flex;
  flex-wrap: wrap;
  gap: 0.125rem;
  padding: 0.125rem;
}

.workspace__bridge-tab {
  background: transparent;
  border: 0;
  border-radius: var(--office-radius-sm);
  color: var(--office-surface-foreground);
  cursor: pointer;
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 500;
  line-height: var(--office-leading-xs);
  padding: 0.25rem 0.45rem;
}

.workspace__bridge-tab--active {
  background: var(--office-background);
  box-shadow: var(--office-shadow-card);
  color: var(--office-foreground);
  font-weight: 600;
}

.workspace__bridge-btn {
  background: var(--office-background);
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-sm);
  color: var(--office-foreground);
  cursor: pointer;
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 500;
  line-height: var(--office-leading-xs);
  padding: 0.375rem 0.625rem;
}

.workspace__bridge-btn:hover:not(:disabled) {
  background: var(--office-accent);
}

.workspace__bridge-btn:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.workspace__bridge-btn--xs {
  padding: 0.1875rem 0.45rem;
}

.workspace__bridge-btn--primary {
  background: var(--office-primary);
  border-color: var(--office-primary);
  color: var(--office-primary-foreground);
}

.workspace__bridge-btn--primary:hover:not(:disabled) {
  background: var(--office-primary);
  opacity: 0.92;
}

.workspace__bridge-textarea {
  background: var(--office-background);
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-sm);
  color: var(--office-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
  padding: 0.375rem 0.5rem;
  resize: vertical;
  width: 100%;
}

.workspace__bridge-pre {
  background: var(--office-code);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  color: var(--office-code-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
  margin: 0;
  max-height: 11rem;
  overflow: auto;
  padding: 0.5rem;
  white-space: pre-wrap;
  word-break: break-word;
}

.workspace__bridge-preview {
  background: var(--office-surface);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  display: flex;
  flex-direction: column;
  gap: var(--office-control-gap);
  padding: 0.5rem;
}

.workspace__bridge-preview-img {
  background: var(--office-background);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  display: block;
  height: auto;
  max-height: 12rem;
  object-fit: contain;
  width: 100%;
}

.workspace__bridge-switch {
  align-items: center;
  color: var(--office-foreground);
  cursor: pointer;
  display: flex;
  font-size: var(--office-text-xs);
  gap: 0.5rem;
  line-height: var(--office-leading-xs);
}

.workspace__bridge-switch input {
  accent-color: var(--office-primary);
  cursor: pointer;
  flex: 0 0 auto;
}

.workspace__bridge-switch code {
  background: var(--office-code);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  color: var(--office-code-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-xs);
  padding: 0 0.25rem;
}

@media (max-width: 1080px) {
  .workspace {
    height: auto;
    max-height: none;
    overflow: visible;
  }

  .workspace__body {
    grid-template-columns: 1fr;
    height: auto;
    overflow: visible;
  }

  .workspace__canvas {
    height: 600px;
  }

  .workspace__sidebar {
    overflow: visible;
    padding-right: 0;
  }
}
</style>
