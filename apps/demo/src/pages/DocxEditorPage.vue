<template>
  <DemoStageShell
    title="DOCX Editor"
    icon="file-text"
    accent="docx"
    :file-name="editor.fileName"
    page-test-id="docx-editor-page"
    stage-class="product-surface"
    bar-label="DOCX editor controls"
  >
    <template #actions>
      <button
        class="ds-btn"
        data-testid="docx-editor-load-sample"
        type="button"
        :disabled="editor?.isImporting"
        @click="loadSample()"
      >
        <OfficeIcon name="file-text" :size="13" />
        <span>示例</span>
      </button>
      <button
        class="ds-btn"
        data-testid="editor-new"
        type="button"
        @click="editor.newDocument()"
      >
        <OfficeIcon name="plus" :size="13" />
        <span>新建</span>
      </button>
      <span class="ds-select-wrap">
        <select
          class="ds-select"
          data-testid="editor-revision-display"
          aria-label="修订显示"
          :value="editor.revisionDisplay"
          @change="editor.setRevisionDisplay(($event.target as HTMLSelectElement).value as 'inline' | 'balloons' | 'none')"
        >
          <option value="inline">行内</option>
          <option value="balloons">批注框</option>
          <option value="none">不显示</option>
        </select>
      </span>
      <label class="ds-toggle">
        <input
          data-testid="editor-readonly"
          type="checkbox"
          :checked="isReadOnly"
          @change="isReadOnly = ($event.target as HTMLInputElement).checked"
        />
        <span>只读</span>
      </label>
    </template>

    <DocxEditorViewer
      ref="editorRef"
      v-if="editor"
      :editor="editor"
      :editable="!isReadOnly"
      :can-toggle-read-only="true"
      :show-toolbar="true"
      :show-find="true"
      :show-page-setup="true"
      :show-style-preview="true"
      :show-comment-tools="true"
      :show-list-depth="true"
      :show-column-controls="true"
      @update:editable="isReadOnly = !$event"
      :is-dark="isDark"
      style="height: 100%;"
    />
    <div v-else class="empty"><p>编辑器正在初始化……</p></div>

    <template #footer>
      <div class="ds-dev-grid">
        <div data-testid="page-status" :data-state="pageState">状态：{{ pageState }}</div>
        <div data-testid="loaded-file">文件：{{ editor.fileName }}</div>
        <div data-testid="editor-editable-state" :data-state="isReadOnly ? 'readonly' : 'editable'">
          编辑：{{ isReadOnly ? "关闭" : "开启" }}
        </div>
        <div data-testid="editor-history-state" :data-can-undo="String(editor.canUndo)" :data-can-redo="String(editor.canRedo)">
          历史：撤销={{ editor.canUndo }}，重做={{ editor.canRedo }}
        </div>
        <p v-if="editor.importError" class="ds-error load-error" data-testid="load-error" :data-error-code="editorErrorCode">
          {{ editorErrorCode }}: {{ editor.importError.message }}
        </p>
      </div>

      <details class="ds-dev-details" data-testid="editor-api-fixture-panel">
        <summary>自动化 API 夹具（不计入验收）</summary>
        <div class="dev-details-body">
          <p class="acceptance-note">
            表格、图片和格式验收必须通过真实工具栏与指针操作完成。此面板只暴露公开 API 的
            只读快照和导出字节夹具，不是验收路径。
          </p>
          <div class="acceptance-actions">
            <button class="ds-btn ds-btn--xs" data-testid="editor-find-toggle" type="button" @click="editorRef?.toggleFind()">
              查找
            </button>
            <button class="ds-btn ds-btn--xs" data-testid="editor-accept-all-changes" type="button" @click="editor.acceptAllTrackedChanges()">
              接受全部
            </button>
            <button class="ds-btn ds-btn--xs" data-testid="editor-reject-all-changes" type="button" @click="editor.rejectAllTrackedChanges()">
              拒绝全部
            </button>
            <button class="ds-btn ds-btn--xs" data-testid="editor-export-bytes-fixture" type="button" @click="exportAcceptanceBytes">
              读取导出字节
            </button>
          </div>
          <pre data-testid="editor-selection-snapshot" class="acceptance-snapshot">{{ selectionSnapshot }}</pre>
          <pre data-testid="editor-model-snapshot" class="acceptance-snapshot">{{ modelSnapshot }}</pre>
          <pre data-testid="editor-export-bytes-state" :data-state="exportBytesState" class="acceptance-snapshot">{{ exportBytesSnapshot }}</pre>
        </div>
      </details>
    </template>
  </DemoStageShell>
</template>

<script setup lang="ts">
import { computed, onMounted, ref } from "vue"
import { DocxEditorViewer, useDocxEditor } from "@arcships/vue-docx"
import { OfficeIcon } from "@arcships/vue-ui"
import { createBlankDocumentModel, type DocModel } from "@arcships/docx-core"
import DemoStageShell from "../site/components/DemoStageShell.vue"
import { readDemoTheme } from "../lib/demo-visual-settings"

// ── Starter model ────────────────────────────────────────────────────
const starterModel: DocModel = {
  ...createBlankDocumentModel(),
  nodes: [
    {
      type: "paragraph",
      style: { headingLevel: 1 },
      children: [{ type: "text", text: "Quarterly Planning Brief" }],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "The team is preparing the next quarter around " },
        { type: "text", text: "customer retention", style: { bold: true } },
        { type: "text", text: ", " },
        { type: "text", text: "faster delivery", style: { italic: true } },
        { type: "text", text: ", " },
        { type: "text", text: "clear ownership", style: { underline: true } },
        { type: "text", text: ", and a smaller set of measurable goals." },
      ],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "This paragraph is ready for editing. Select a phrase, apply a format, and keep writing without leaving the page." },
      ],
    },
    {
      type: "paragraph",
      style: { headingLevel: 2 },
      children: [{ type: "text", text: "Priorities" }],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "1. Finalize the launch plan and assign owners." },
      ],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "2. Review customer feedback from the last quarter." },
      ],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "3. Confirm the budget, key risks, and delivery milestones." },
      ],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "4. Share the approved brief with the project team." },
      ],
    },
    {
      type: "paragraph",
      children: [
        { type: "text", text: "团队备注：下周五前完成评审并同步风险。" },
      ],
    },
    {
      type: "paragraph",
      style: { headingLevel: 2 },
      children: [{ type: "text", text: "Ownership" }],
    },
    {
      type: "table",
      style: { layout: "fixed", widthTwips: 7200, columnWidthsTwips: [2400, 2400, 2400] },
      rows: [
        {
          type: "table-row",
          cells: [
            {
              type: "table-cell",
              style: { rowSpan: 2, backgroundColor: "#eff6ff", verticalAlign: "center" },
              nodes: [{ type: "paragraph", children: [{ type: "text", text: "Launch readiness", style: { bold: true } }] }],
            },
            {
              type: "table-cell",
              nodes: [{ type: "paragraph", children: [{ type: "text", text: "Product" }] }],
            },
            {
              type: "table-cell",
              nodes: [{ type: "paragraph", children: [{ type: "text", text: "On track" }] }],
            },
          ],
        },
        {
          type: "table-row",
          cells: [
            {
              type: "table-cell",
              style: { vMergeContinuation: true },
              nodes: [{ type: "paragraph", children: [{ type: "text", text: "" }] }],
            },
            {
              type: "table-cell",
              nodes: [{ type: "paragraph", children: [{ type: "text", text: "Operations" }] }],
            },
            {
              type: "table-cell",
              nodes: [{ type: "paragraph", children: [{ type: "text", text: "Reviewing risks" }] }],
            },
          ],
        },
      ],
    },
  ],
}

// ── Editor ───────────────────────────────────────────────────────────
const editorRef = ref<InstanceType<typeof DocxEditorViewer>>()
const editor = useDocxEditor({
  starterModel,
  initialFileName: "quarterly-planning-brief.docx",
  initialDocumentTheme: "light",
})

// The reference editor route opens the shared fixture; the demo route must show
// the same document by default so the product region is compared like for like.
// `?doc=<file>` (query, before the hash) selects another sample; the header
// button re-opens the default.
const DEFAULT_SAMPLE_DOC = "demo.docx"

function requestedSampleDoc(): string {
  const requested = new URLSearchParams(globalThis.location?.search ?? "").get("doc")
  return requested?.endsWith(".docx") ? requested : DEFAULT_SAMPLE_DOC
}

async function loadSample(fileName = requestedSampleDoc()): Promise<void> {
  const response = await fetch(`/samples/${encodeURIComponent(fileName)}`)
  if (!response.ok) return
  const buffer = await response.arrayBuffer()
  const file = new File([buffer], fileName, {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  })
  await editor.importDocxFile(file)
}

onMounted(() => {
  void loadSample()
})

type PageState = "idle" | "loading" | "ready" | "error"

const pageState = computed<PageState>(() => {
  if (editor.isImporting) return "loading"
  if (editor.importError) return "error"
  return "ready"
})

const editorErrorCode = computed(() => {
  const code = (editor.importError as Error & { code?: unknown } | undefined)?.code
  return typeof code === "string" ? code : "PARSE_FAILED"
})

function textOfParagraph(node: DocModel["nodes"][number]): string {
  if (node.type !== "paragraph") return ""
  return node.children
    .map((child) => child.type === "text" ? child.text : "")
    .join("")
}

function summarizeNode(node: DocModel["nodes"][number]) {
  if (node.type === "paragraph") {
    return {
      type: node.type,
      text: textOfParagraph(node),
      runs: node.children.map((child) => {
        if (child.type === "text") {
          return { type: child.type, text: child.text, style: child.style ?? null }
        }
        if (child.type === "image") {
          return {
            type: child.type,
            alt: child.alt ?? null,
            widthPx: child.widthPx ?? null,
            heightPx: child.heightPx ?? null,
            floating: child.floating ?? null,
          }
        }
        return { type: child.type }
      }),
    }
  }

  return {
    type: node.type,
    style: {
      widthTwips: node.style?.widthTwips ?? null,
      layout: node.style?.layout ?? null,
      columnWidthsTwips: node.style?.columnWidthsTwips ?? null,
    },
    rows: node.rows.map((row) => ({
      cells: row.cells.map((cell) => ({
        text: cell.nodes.map((cellNode) => textOfParagraph(cellNode)).join(""),
      })),
    })),
  }
}

const modelSnapshot = computed(() => JSON.stringify({
  nodes: editor.model.nodes.map(summarizeNode),
  tableCount: editor.model.nodes.filter((node) => node.type === "table").length,
  imageCount: editor.model.nodes.reduce((count, node) => {
    if (node.type !== "paragraph") return count
    return count + node.children.filter((child) => child.type === "image").length
  }, 0),
}))

const selectionSnapshot = computed(() => JSON.stringify({
  selection: editor.selection,
  activeTextRange: editor.activeTextRange ?? null,
  historyRestoreRequest: editor.historyRestoreRequest ?? null,
}))

// ── UI toggles ───────────────────────────────────────────────────────
const isReadOnly = ref(false)
const isDark = readDemoTheme() === "dark"

const exportBytesState = ref<"idle" | "running" | "ready" | "error">("idle")
const exportBytesSnapshot = ref("")

async function exportAcceptanceBytes(): Promise<void> {
  exportBytesState.value = "running"
  try {
    const bytes = await editor.getDocxBytes()
    const blob = await editor.getDocxBlob()
    exportBytesSnapshot.value = JSON.stringify({
      bytes: bytes.byteLength,
      signature: Array.from(new Uint8Array(bytes).slice(0, 4)),
      blobType: blob.type,
      blobSize: blob.size,
    })
    exportBytesState.value = "ready"
  } catch (error) {
    exportBytesState.value = "error"
    exportBytesSnapshot.value = error instanceof Error
      ? `${error.name}: ${error.message}`
      : String(error)
  }
}
</script>

<style scoped>
.load-error { grid-column: 1 / -1; margin: 0; }
.dev-details-body { padding: 10px 12px; }
.acceptance-actions { display: flex; gap: 6px; flex-wrap: wrap; margin-top: 8px; }
.acceptance-note { margin: 0; color: var(--muted-foreground); font-size: 12px; line-height: 1.5; }
.acceptance-snapshot { margin: 8px 0 0; max-height: 96px; overflow: auto; white-space: pre-wrap; overflow-wrap: anywhere; font-size: 11px; color: var(--muted-foreground); }
.empty { display: flex; align-items: center; justify-content: center; height: 200px; color: var(--muted-foreground); }
</style>
