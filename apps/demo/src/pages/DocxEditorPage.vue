<template>
  <div class="page" data-testid="docx-editor-page">
    <header class="demo-bar" aria-label="DOCX editor controls">
      <div class="demo-bar__title">
        <h1>DOCX Editor</h1>
        <span class="demo-pill" :title="editor.fileName">{{ editor.fileName }}</span>
      </div>
      <div class="demo-bar__actions">
        <button data-testid="docx-editor-load-sample" type="button" :disabled="editor?.isImporting" @click="loadSample()">
          打开示例
        </button>
        <button data-testid="editor-find-toggle" type="button" @click="editorRef?.toggleFind()">
          查找
        </button>
        <label class="demo-field-inline">
          <span>修订</span>
          <select
            data-testid="editor-revision-display"
            :value="editor.revisionDisplay"
            @change="editor.setRevisionDisplay(($event.target as HTMLSelectElement).value as 'inline' | 'balloons' | 'none')"
          >
            <option value="inline">行内</option>
            <option value="balloons">批注框</option>
            <option value="none">不显示</option>
          </select>
        </label>
        <button data-testid="editor-accept-all-changes" type="button" @click="editor.acceptAllTrackedChanges()">接受全部</button>
        <button data-testid="editor-reject-all-changes" type="button" @click="editor.rejectAllTrackedChanges()">拒绝全部</button>
        <button data-testid="editor-new" type="button" @click="editor.newDocument()">新建</button>
        <label class="toggle-label">
          <input data-testid="editor-readonly" type="checkbox" :checked="isReadOnly" @change="isReadOnly = ($event.target as HTMLInputElement).checked" />
          只读
        </label>
      </div>
    </header>

    <div class="editor-container product-surface">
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
    </div>

    <div class="editor-runtime-state verification-section">
      <div data-testid="page-status" :data-state="pageState">状态：{{ pageState }}</div>
      <div data-testid="loaded-file">文件：{{ editor.fileName }}</div>
      <div data-testid="editor-editable-state" :data-state="isReadOnly ? 'readonly' : 'editable'">
        编辑：{{ isReadOnly ? "关闭" : "开启" }}
      </div>
      <div data-testid="editor-history-state" :data-can-undo="String(editor.canUndo)" :data-can-redo="String(editor.canRedo)">
        历史：撤销={{ editor.canUndo }}，重做={{ editor.canRedo }}
      </div>
      <p v-if="editor.importError" class="error" data-testid="load-error" :data-error-code="editorErrorCode">
        {{ editorErrorCode }}: {{ editor.importError.message }}
      </p>
    </div>

    <details class="acceptance-panel" data-testid="editor-api-fixture-panel">
      <summary>自动化 API 夹具（不计入验收）</summary>
      <p class="acceptance-note">
        表格、图片和格式验收必须通过真实工具栏与指针操作完成。此面板只暴露公开 API 的
        只读快照和导出字节夹具，不是验收路径。
      </p>
      <div class="acceptance-actions">
        <button data-testid="editor-export-bytes-fixture" class="btn-secondary" @click="exportAcceptanceBytes">读取导出字节</button>
      </div>
      <pre data-testid="editor-selection-snapshot" class="acceptance-snapshot">{{ selectionSnapshot }}</pre>
      <pre data-testid="editor-model-snapshot" class="acceptance-snapshot">{{ modelSnapshot }}</pre>
      <pre data-testid="editor-export-bytes-state" :data-state="exportBytesState" class="acceptance-snapshot">{{ exportBytesSnapshot }}</pre>
    </details>
  </div>
</template>

<script setup lang="ts">
import { computed, onMounted, ref } from "vue"
import { DocxEditorViewer, useDocxEditor } from "@arcships/vue-docx"
import { createBlankDocumentModel, type DocModel } from "@arcships/docx-core"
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
.page { display: flex; flex: 1; flex-direction: column; gap: 4px; padding: 4px 12px 12px; width: 100%; min-width: 0; }
.demo-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 4px 10px; min-height: 32px; padding: 2px 10px; border: 0; border-bottom: 0.5px solid var(--border); border-radius: 0; background: transparent; }
.demo-bar__title { display: flex; align-items: center; gap: 6px; min-width: 0; }
h1 { margin: 0; font-size: 12px; font-weight: 600; letter-spacing: -0.01em; color: var(--muted-foreground); white-space: nowrap; }
.demo-pill { padding: 1px 7px; border-radius: 999px; background: var(--surface-subtle); border: 0.5px solid var(--border); color: var(--muted-foreground); font-size: 11px; max-width: 220px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.demo-bar__actions { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
.demo-bar__actions button { min-height: 24px; padding: 2px 8px; font-size: 11.5px; }
.demo-field-inline { display: inline-flex; align-items: center; gap: 4px; font-size: 11.5px; color: var(--muted-foreground); white-space: nowrap; }
.demo-field-inline select { min-height: 24px; padding: 1px 6px; font-size: 11.5px; }
.btn-secondary { padding: 4px 10px; border: 0.5px solid var(--border); background: var(--background); color: var(--foreground); border-radius: var(--radius-md); cursor: pointer; font-size: 12px; box-shadow: var(--shadow-sm); }
.btn-secondary:hover { background: var(--accent); }
.toggle-label { display: inline-flex; align-items: center; gap: 4px; font-size: 11.5px; color: var(--muted-foreground); cursor: pointer; user-select: none; white-space: nowrap; }
.editor-container { height: calc(100dvh - 88px); min-height: 640px; border: 0.5px solid var(--border); border-radius: var(--radius-lg); overflow: hidden; background: var(--surface-subtle); box-shadow: var(--shadow-sm); }
.verification-section { margin-top: 2px; }
.editor-runtime-state { display: flex; gap: 8px 16px; align-items: center; flex-wrap: wrap; padding: 6px 10px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--surface-subtle); color: var(--muted-foreground); font-size: 12px; }
.error { color: color-mix(in oklch, var(--destructive) 78%, var(--foreground)); margin: 0; }
.acceptance-panel { margin: 0; padding: 8px 12px; border: 0.5px solid var(--border); border-radius: var(--radius-md); background: var(--surface-subtle); }
.acceptance-panel summary { cursor: pointer; font-size: 12px; font-weight: 600; color: var(--foreground); }
.acceptance-actions { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 8px; }
.acceptance-note { margin: 6px 0 0; color: var(--muted-foreground); font-size: 12px; line-height: 1.5; }
.acceptance-snapshot { margin: 8px 0 0; max-height: 96px; overflow: auto; white-space: pre-wrap; overflow-wrap: anywhere; font-size: 11px; color: var(--muted-foreground); }
.empty { display: flex; align-items: center; justify-content: center; height: 200px; color: var(--muted-foreground); }
@media (max-width: 760px) {
  .page { padding: 6px 8px 10px; }
  .editor-container { height: 640px; min-height: 520px; }
}
</style>
