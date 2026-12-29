import type { DocPageDef } from "../../types"

export const INTRO_AND_FORMAT_DOCS_EN: DocPageDef[] = [
  // =========================================================================
  // 1. getting-started
  // =========================================================================
  {
    slug: "getting-started",
    group: "开始",
    title: "Getting Started",
    enTitle: "Getting Started",
    description:
      "Install only the npm packages you need in 5 minutes and add viewing, editing, and AI sessions for five document formats to your Vue 3 app.",
    accent: "neutral",
    badge: "v0.11.0",
    packages: [
      "@arcships/vue-docx",
      "@arcships/vue-xlsx",
      "@arcships/vue-pptx",
      "@arcships/vue-pdf",
      "@arcships/vue-ofd",
      "@arcships/vue-ui",
    ],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "choose-packages",
        title: "Choose Only the Packages You Need",
        blocks: [
          {
            type: "p",
            text: "Agentic Office UI `v0.11.0` is split into 12 npm packages. Install only the formats you need rather than the entire suite. Vue component packages require Vue 3 (`>=3.2.25 <4`).",
          },
          {
            type: "table",
            headers: ["What You Want to Do", "Packages to Install", "Common Entry Points"],
            rows: [
              ["View / edit DOCX", "`@arcships/vue-docx` `@arcships/docx-core`", "`DocxViewer`, `DocxEditor`, `useDocxEditor`"],
              ["View / edit XLSX & formulas", "`@arcships/vue-xlsx` `@arcships/xlsx-core`", "`XlsxViewer`, `XlsxSheetSurface`, `useXlsxViewerController`"],
              ["Browse / present / edit PPTX", "`@arcships/vue-pptx` `@arcships/pptx-core`", "`PptxViewer`, `PptxEditor`, `PptxStage`"],
              ["View / annotate / redact PDF", "`@arcships/vue-pdf`", "`PdfViewer`, `PdfEditor`, `PdfSurface`"],
              ["View / edit / verify OFD", "`@arcships/vue-ofd` `@arcships/ofd-core`", "`OfdViewer`, `OfdEditor`, `verifyOfdSeals`"],
              ["Cross-format selection & object references", "`@arcships/office-interaction`", "`OfficeObjectReference`, `OfficeEditableSession`"],
              ["Headless Agent & MCP integration", "`@arcships/office-agent`", "`createOfficeAgentRuntime`, `openOfficeSession`"],
              ["Shared toolbar, theme, icons & UI components", "`@arcships/vue-ui`", "`OfficeThemeProvider`, `OfficeIcon`, `CsvViewer`, `FileSystem`"],
            ],
          },
          {
            type: "callout",
            variant: "info",
            title: "WASM Is Bundled in Each Package",
            text: "The WASM binaries required by the XLSX formula engine, DOCX, and PDF ship inside their respective npm packages. They work out of the box with no manual download or self-hosting required.",
          },
        ],
      },
      {
        id: "install",
        title: "Install Dependencies",
        blocks: [
          {
            type: "p",
            text: "The example below installs the core package, Vue component package, and shared UI theme package for DOCX editing. Swap the package names using the table above to add other formats.",
          },
          {
            type: "install",
            title: "Install core and Vue packages",
            packages: ["@arcships/vue-docx", "@arcships/docx-core", "@arcships/vue-ui"],
          },
          {
            type: "install",
            title: "Optional: Add AI Agent session support",
            packages: ["@arcships/office-agent", "@arcships/office-interaction"],
          },
        ],
      },
      {
        id: "styles",
        title: "Import Styles and Theme Variables",
        blocks: [
          {
            type: "p",
            text: "In your entry file, import `./style.css` for each format package you use along with `@arcships/vue-ui/style.css` and `@arcships/vue-ui/theme.css`. This enables `light` / `dark` / `system` themes, hairline borders (0.5px), and `OfficeIcon` icons.",
          },
          {
            type: "code",
            lang: "ts",
            title: "src/main.ts",
            code: `import { createApp } from "vue"
import App from "./App.vue"

// Import styles only for the formats you use
import "@arcships/vue-docx/style.css"
import "@arcships/vue-xlsx/style.css"
import "@arcships/vue-pptx/style.css"
import "@arcships/vue-pdf/style.css"
import "@arcships/vue-ofd/style.css"

// Base styles and theme variables
import "@arcships/vue-ui/style.css"
import "@arcships/vue-ui/theme.css"

createApp(App).mount("#app")`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "Built-in Print Styles",
            text: "Every viewer ships with `@media print` rules. Browser printing automatically hides toolbars, sidebars, and status bars and paginates output to match the document page size.",
          },
        ],
      },
      {
        id: "minimal-example",
        title: "Minimal Vue 3 Example",
        blocks: [
          {
            type: "p",
            text: "Pass an `ArrayBuffer` to `<DocxViewer>` to get pagination, thumbnails, search, tracked changes, comments, and printing immediately.",
          },
          {
            type: "code",
            lang: "vue",
            title: "App.vue",
            code: `<script setup lang="ts">
import { shallowRef } from "vue"
import { DocxViewer } from "@arcships/vue-docx"
import "@arcships/vue-docx/style.css"

const fileBytes = shallowRef<ArrayBuffer>()
const fileName = shallowRef<string>()

async function handleFileChange(event: Event) {
  const file = (event.target as HTMLInputElement).files?.[0]
  if (!file) return
  fileName.value = file.name
  fileBytes.value = await file.arrayBuffer()
}
</script>

<template>
  <input
    type="file"
    accept=".docx,.docm,.dotx,.odt"
    @change="handleFileChange"
  />
  <div style="height: 760px">
    <DocxViewer
      :file="fileBytes"
      :file-name="fileName"
      :show-toolbar="true"
      @load-error="(err) => console.error(err.message)"
    />
  </div>
</template>`,
          },
        ],
      },
      {
        id: "layer-decision",
        title: "Choosing Between Viewer, Editor, and Surface",
        blocks: [
          {
            type: "p",
            text: "Every format provides three component tiers, ranging from turnkey chrome to a completely bare document canvas:",
          },
          {
            type: "table",
            headers: ["Component Tier", "Examples", "Included Chrome", "Best For"],
            rows: [
              ["**Viewer (read-only)**", "`DocxViewer`, `XlsxViewer`, `PptxViewer`, `PdfViewer`, `OfdViewer`", "Toolbar, search, zoom, thumbnails/outline, print", "Preview pages, approval review, knowledge base readers"],
              ["**Editor (editable)**", "`DocxEditor`, `XlsxViewer` (`chrome-variant=\"editor\"`), `PptxEditor`, `PdfEditor`, `OfdEditor`", "Full toolbar, right-hand inspector pane, undo/redo, export", "Online document editing, financial modeling, contract redaction, digital signing"],
              ["**Surface (canvas only)**", "`DocxDocumentSurface`, `XlsxSheetSurface`, `PptxStage`, `PdfSurface`, `OfdPageCanvas`", "No toolbar or frame — document content only", "Custom top-bar workbenches, split-screen AI chat, embedded preview cards"],
            ],
          },
        ],
      },
      {
        id: "worker-wasm",
        title: "Bundling WASM and Workers with Vite",
        blocks: [
          {
            type: "p",
            text: "The WASM binaries and Worker scripts for DOCX, XLSX, and PDF are exposed via npm `exports` subpaths. Use the static reference patterns below so Vite 5/6/7 automatically resolves paths and content hashes:",
          },
          {
            type: "ul",
            items: [
              "**DOCX**: Import `bundledDocxWasmUrl` from `@arcships/docx-core/wasm-url`, and load the Worker with `new URL(\"@arcships/docx-core/worker\", import.meta.url)`.",
              "**XLSX**: Import `bundledXlsxWasmUrl` from `@arcships/xlsx-core/wasm-url`, and load the Worker with `new URL(\"@arcships/xlsx-core/worker\", import.meta.url)`.",
              "**PDF**: Import `bundledPdfiumWasmUrl` from `@arcships/vue-pdf` or `@arcships/vue-pdf/headless`.",
              "**Dispose manual runtimes**: High-level components automatically clean up internal Workers and `ObjectURL`s. If you create a runtime manually and pass it via `:runtime`, call `runtime.dispose()` on unmount.",
            ],
          },
          {
            type: "p",
            text: "Next, explore the 6 hands-on patterns in [Usage Scenarios & Recipes](/#/docs/scenarios-recipes), or check the [Component API Reference](/#/docs/api-components) for full props and events.",
          },
          {
            type: "demo-card",
            title: "Agent Workspace Live Demo",
            desc: "Open all five formats in one workspace and try selection references, revision diff review, and AI tool calls.",
            to: "/agent-workspace",
            accent: "neutral",
            badge: "Recommended",
            cta: "Open Agent Workspace",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 2. scenarios-recipes
  // =========================================================================
  {
    slug: "scenarios-recipes",
    group: "开始",
    title: "Usage Scenarios & Recipes",
    enTitle: "Usage Scenarios & Recipes",
    description:
      "6 copy-paste recipes: AI review copilot, multi-format workbench, custom toolbars, large-file lazy loading, dark theme printing, and cross-frame Agent bridges.",
    accent: "neutral",
    badge: "Hands-on Guide",
    packages: [
      "@arcships/vue-docx",
      "@arcships/vue-xlsx",
      "@arcships/vue-pptx",
      "@arcships/vue-pdf",
      "@arcships/vue-ofd",
      "@arcships/vue-ui",
      "@arcships/office-agent",
    ],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "recipe-ai-copilot",
        title: "Recipe 1: AI Review and Revision Approval",
        blocks: [
          {
            type: "p",
            text: "When a user selects text in a document, listen for `@reference-confirm` to attach the reference to your AI chat box. When the AI returns suggested edits, apply them via `useDocxAgentSession` in `review` mode so they render directly as `w:ins`/`w:del` tracked changes. After the user accepts them, call `toBytes()` to export and upload to your backend.",
          },
          {
            type: "code",
            lang: "vue",
            title: "DocxCopilotPane.vue",
            code: `<script setup lang="ts">
import { shallowRef } from "vue"
import {
  DocxDocumentSurface,
  useDocxAgentSession,
  useDocxEditor,
  type DocModel,
  type OfficeReferenceConfirmEvent,
} from "@arcships/vue-docx"
import "@arcships/vue-docx/style.css"

const props = defineProps<{
  model: DocModel
  sourceBytes: Uint8Array
}>()

const editor = useDocxEditor({
  starterModel: props.model,
})

const session = useDocxAgentSession(editor, {
  sourceBytes: () => props.sourceBytes,
  fileName: "contract.docx",
  defaultMode: "review",
  defaultAuthor: "AI Reviewer",
})

const activeRef = shallowRef<OfficeReferenceConfirmEvent | null>(null)

function onReferenceConfirm(event: OfficeReferenceConfirmEvent) {
  // Attach the confirmed reference to your AI chat box (e.g., pinned above the input)
  activeRef.value = event
}

async function proposeRevision(nodeIndex: number, replacement: string) {
  await session.applyAgentTransaction(
    {
      description: "Standardize liquidated damages clause",
      calls: [
        {
          tool: "replace_paragraph_text",
          args: { nodeIndex, text: replacement },
          target: activeRef.value?.reference,
        },
      ],
    },
    { mode: "review", author: "AI Reviewer" },
  )
}

async function commitAndUpload() {
  session.acceptAllProposals()
  const bytes = await session.toBytes()
  await fetch("/api/documents/contract/save", {
    method: "PUT",
    headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
    body: bytes,
  })
}
</script>

<template>
  <div class="copilot-toolbar">
    <button @click="proposeRevision(2, 'The breaching party shall pay liquidated damages equal to 5% of the total contract value.')">Propose Revision</button>
    <button @click="session.acceptAllProposals()">Accept All ({{ session.pendingProposals.value.length }})</button>
    <button @click="session.rejectAllProposals()">Reject All</button>
    <button @click="commitAndUpload">Save &amp; Upload</button>
  </div>
  <DocxDocumentSurface
    :model="session.model.value"
    selection-mode="content"
    revision-display="balloons"
    :show-comments="true"
    @reference-confirm="onReferenceConfirm"
  />
</template>`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "Works in Background Scripts Too",
            text: "For batch processing in a Worker or Node.js script, call `openOfficeSession(bytes, { fileName: \"contract.docx\", loaders })` to get the exact same session interface. See the [Office Agent Guide](/#/docs/office-agent) for details.",
          },
        ],
      },
      {
        id: "recipe-multi-format-workbench",
        title: "Recipe 2: Multi-Format Workbench with FileSystem",
        blocks: [
          {
            type: "p",
            text: "`<FileSystem>` from `@arcships/vue-ui` includes a folder tree and four view modes. Switch by file extension inside the `#preview` slot to wire up DOCX, XLSX, PPTX, PDF, OFD, and CSV previews.",
          },
          {
            type: "code",
            lang: "vue",
            title: "MultiFormatWorkbench.vue",
            code: `<script setup lang="ts">
import { shallowRef } from "vue"
import { CsvViewer, FileSystem, type FileSystemItem } from "@arcships/vue-ui"
import { DocxViewer } from "@arcships/vue-docx"
import { XlsxViewer, useXlsxViewerController } from "@arcships/vue-xlsx"
import { PptxViewer } from "@arcships/vue-pptx"
import { PdfViewer } from "@arcships/vue-pdf"
import { OfdViewer } from "@arcships/vue-ofd"

const props = defineProps<{ items: FileSystemItem[] }>()
const activeBytes = shallowRef<ArrayBuffer | null>(null)
const activeName = shallowRef("")
const activeExt = shallowRef("")

const xlsxController = useXlsxViewerController({
  fileName: "workbook.xlsx",
})

function resolveExt(name: string): string {
  return name.split(".").pop()?.toLowerCase() ?? ""
}

async function loadPreviewBytes(item: FileSystemItem, url: string | null) {
  activeName.value = item.name
  activeExt.value = resolveExt(item.name)
  if (!url) {
    activeBytes.value = null
    return
  }
  const res = await fetch(url)
  const buffer = await res.arrayBuffer()
  activeBytes.value = buffer
  if (["xlsx", "xlsm", "xlsb", "xls"].includes(activeExt.value)) {
    await xlsxController.loadFile(buffer, item.name)
  }
}
</script>

<template>
  <FileSystem :items="props.items" style="height: 760px">
    <template #preview="{ item, url }">
      <div
        v-if="item"
        class="preview-host"
        @vue:mounted="loadPreviewBytes(item, url)"
        @vue:updated="() => item.name !== activeName && loadPreviewBytes(item, url)"
      >
        <DocxViewer v-if="['docx', 'docm', 'dotx', 'odt'].includes(activeExt)" :file="activeBytes ?? undefined" :file-name="activeName" />
        <XlsxViewer v-else-if="['xlsx', 'xlsm', 'xlsb', 'xls'].includes(activeExt)" :controller="xlsxController" height="100%" />
        <PptxViewer v-else-if="['pptx', 'pptm', 'ppsx'].includes(activeExt)" :source="activeBytes ?? undefined" mode="browse" />
        <PdfViewer v-else-if="activeExt === 'pdf' && url" :source="{ kind: 'url', url }" />
        <OfdViewer v-else-if="activeExt === 'ofd'" :source="activeBytes" :file-name="activeName" />
        <CsvViewer v-else-if="['csv', 'tsv'].includes(activeExt)" :src="url ?? undefined" :file-name="activeName" />
      </div>
    </template>
  </FileSystem>
</template>`,
          },
        ],
      },
      {
        id: "recipe-headless-surface",
        title: "Recipe 3: Bare Surface with Your Own Toolbar",
        blocks: [
          {
            type: "p",
            text: "If your app already has a unified top bar (such as a collaboration suite header), mount a frameless `Surface` or `PptxStage` and place undo, redo, zoom, paging, and save controls in your own toolbar.",
          },
          {
            type: "code",
            lang: "vue",
            title: "CustomDeckToolbar.vue",
            code: `<script setup lang="ts">
import { ref } from "vue"
import {
  PptxStage,
  usePptxDocument,
  usePptxPlayback,
  type PptxStageExpose,
} from "@arcships/vue-pptx"
import "@arcships/vue-pptx/style.css"

const props = defineProps<{ deckBytes: ArrayBuffer }>()
const stageRef = ref<PptxStageExpose | null>(null)

const doc = usePptxDocument(() => stageRef.value?.element ?? null, {
  source: () => props.deckBytes,
  session: { renderMode: "slide" },
})
const playback = usePptxPlayback(doc, { autoplay: false })

function zoomIn() {
  void doc.setZoom(Math.min(200, doc.zoomPercent.value + 15))
}
function zoomOut() {
  void doc.setZoom(Math.max(50, doc.zoomPercent.value - 15))
}
</script>

<template>
  <header class="host-topbar">
    <button @click="playback.previous()">Previous</button>
    <span>Slide {{ doc.activeIndex.value + 1 }}</span>
    <button @click="playback.next()">Next</button>
    <button @click="zoomOut">−</button>
    <span>{{ doc.zoomPercent.value }}%</span>
    <button @click="zoomIn">+</button>
  </header>
  <PptxStage ref="stageRef" style="height: 560px" />
</template>`,
          },
        ],
      },
      {
        id: "recipe-performance-splitting",
        title: "Recipe 4: Large Documents and Code Splitting",
        blocks: [
          {
            type: "p",
            text: "Combine Vue's `defineAsyncComponent` for per-format lazy loading, dynamic imports for heavy XLSX chart/map/WebGL subpaths, and `deferLoadingAboveBytes` for large files to shrink initial bundle size and keep scrolling responsive.",
          },
          {
            type: "code",
            lang: "ts",
            title: "lazy-office-loaders.ts",
            code: `import { defineAsyncComponent } from "vue"
import { useXlsxViewerController } from "@arcships/vue-xlsx"
import { createXlsxRuntime } from "@arcships/xlsx-core/runtime"
import { bundledXlsxWasmUrl } from "@arcships/xlsx-core/wasm-url"

// 1. Lazy-load each format only when a user opens that file type
export const AsyncDocxEditor = defineAsyncComponent(
  () => import("@arcships/vue-docx").then((m) => m.DocxEditor),
)
export const AsyncPdfEditor = defineAsyncComponent(
  () => import("@arcships/vue-pdf").then((m) => m.PdfEditor),
)

// 2. Dynamically import heavy chart / map / WebGL extensions on demand
export async function loadXlsxChartGeometry() {
  return import("@arcships/vue-xlsx/chart")
}

// 3. Per-instance Worker isolation + defer parsing above 10 MiB
const workerUrl = new URL("@arcships/xlsx-core/worker", import.meta.url)

export function createLargeWorkbookController(file: ArrayBuffer, fileName: string) {
  const runtime = createXlsxRuntime({
    wasmSource: bundledXlsxWasmUrl,
    createWorker: () => new Worker(workerUrl, { type: "module" }),
  })

  const controller = useXlsxViewerController({
    file,
    fileName,
    deferLoadingAboveBytes: 10 * 1024 * 1024,
    createWorker: () => runtime.createWorkerClient(),
  })

  return { controller, dispose: () => runtime.dispose() }
}`,
          },
          {
            type: "ul",
            items: [
              "**XLSX Canvas / DOM switching**: Keep the default `render-mode=\"canvas\"` for smooth scrolling on sheets with tens of thousands of cells. Switch to `render-mode=\"dom\"` when you need native browser `Ctrl+F` or cell-by-cell screen reader announcements — selection and scroll position are preserved.",
              "**PDF memory bounds**: Cap single-file size with `:max-file-size` and pair it with `default-page-layout=\"continuous\"` so only visible pages are rendered.",
            ],
          },
        ],
      },
      {
        id: "recipe-theme-print-export",
        title: "Recipe 5: Dark Theme, Tailwind Coexistence, and Print Export",
        blocks: [
          {
            type: "p",
            text: "Wrap the document region in `<OfficeThemeProvider>` to scope dark mode, locale (such as `locale=\"zh-CN\"`), and compact density strictly to that subtree without interfering with Tailwind CSS or other UI libraries on your host page. Trigger printing with `window.print()`.",
          },
          {
            type: "code",
            lang: "vue",
            title: "ThemedPrintWorkspace.vue",
            code: `<script setup lang="ts">
import { OfficeThemeProvider } from "@arcships/vue-ui"
import { DocxEditor, useDocxEditor } from "@arcships/vue-docx"
import "@arcships/vue-ui/style.css"
import "@arcships/vue-ui/theme.css"
import "@arcships/vue-docx/style.css"

const editor = useDocxEditor()

function printDocument() {
  // Built-in @media print hides toolbars/sidebars and paginates to paper size
  window.print()
}

async function uploadExportedBytes() {
  const bytes = await editor.getDocxBytes()
  await fetch("/api/files/export", {
    method: "POST",
    headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
    body: bytes,
  })
}
</script>

<template>
  <OfficeThemeProvider theme="dark" density="compact" locale="zh-CN" app="docx">
    <div class="flex items-center gap-2 p-2">
      <button @click="printDocument">Print</button>
      <button @click="uploadExportedBytes">Export &amp; Upload</button>
    </div>
    <DocxEditor :editor="editor" :editable="true" :show-toolbar="true" />
  </OfficeThemeProvider>
</template>`,
          },
        ],
      },
      {
        id: "recipe-cross-frame-agent",
        title: "Recipe 6: Cross-iframe, Multi-Tab, and External Agent Bridges",
        blocks: [
          {
            type: "p",
            text: "`@arcships/office-agent` includes ready-made transports to securely expose an in-page document session to a parent iframe, same-origin tabs, a remote WebSocket server, or the browser's WebMCP API.",
          },
          {
            type: "code",
            lang: "ts",
            title: "agent-bridges.ts",
            code: `import {
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
} from "@arcships/office-agent"
import {
  attachBroadcastChannelBridge,
  attachWindowMessageBridge,
  connectWebSocketBridge,
  registerWebMcpTools,
} from "@arcships/office-agent/transports"

const runtime = createOfficeAgentRuntime()
const bridge = createOfficeAgentBridge(runtime)

// 1. Cross-iframe (explicit origin allowlist + authToken)
const iframeHandle = attachWindowMessageBridge(bridge, {
  allowedOrigins: ["https://workspace.example.com"],
  authToken: "session-token",
})

// 2. Same-origin multi-tab sync
const tabHandle = attachBroadcastChannelBridge(bridge, {
  channelName: "office-tabs-sync",
})

// 3. Remote Agent or desktop app over WebSocket
const wsConn = connectWebSocketBridge(bridge, {
  url: "wss://agent.example.com/office-rpc",
  mode: "mcp",
  reconnect: true,
})

// 4. Register as native browser WebMCP tools
const webMcp = registerWebMcpTools(bridge)

export function cleanupBridges() {
  iframeHandle.dispose()
  tabHandle.dispose()
  wsConn.close()
  webMcp.dispose()
}`,
          },
          {
            type: "p",
            text: "For exact tool parameter definitions and multi-provider adapters, continue to [Agent Tool Schema](/#/docs/agent-tool-schema) and [Agent & Interaction API](/#/docs/api-agent-interaction).",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 3. architecture
  // =========================================================================
  {
    slug: "architecture",
    group: "开始",
    title: "Architecture",
    enTitle: "Architecture",
    description:
      "How humans and AI collaborate on the same document, how the 12 packages are layered, how to plug into your backend, and the shared UI design system.",
    accent: "neutral",
    badge: "Design System v2",
    packages: [
      "@arcships/office-interaction",
      "@arcships/office-agent",
      "@arcships/vue-ui",
    ],
    sections: [
      {
        id: "human-agent-loop",
        title: "The Human–Agent Collaboration Loop",
        blocks: [
          {
            type: "p",
            text: "Agentic Office UI lets **humans** and **AI Agents** operate directly on the exact same document inside the browser. Selection targeting, diff review, acceptance, and file export all happen client-side.",
          },
          {
            type: "ol",
            items: [
              "**Select & reference (Human → AI)**: Select text, spreadsheet cells, slide objects, or a bounding region inside a Viewer or Surface. The component emits a schema-validated `OfficeReferenceConfirmEvent`.",
              "**Apply edits (AI → Document Session)**: `@arcships/office-agent` receives an LLM tool call or MCP request, checks permissions and revision version (preventing concurrent overwrites), and applies the mutation to an in-memory copy of the document.",
              "**Review changes**: In `review` mode, edits appear directly as tracked changes (such as DOCX `w:ins`/`w:del`), highlight boxes, or diff cards so users can accept, reject, or undo them individually or all at once.",
              "**Byte-preserving export**: On save, DOCX and PPTX rewrite only the edited XML parts while keeping the rest of the original archive untouched. PDF and OFD use incremental saves to preserve existing structure and signatures.",
            ],
          },
        ],
      },
      {
        id: "four-layers",
        title: "How the 12 Packages Are Layered",
        blocks: [
          {
            type: "p",
            text: "The 12 npm packages are organized into four dependency layers so you can install selectively and run non-UI logic outside Vue:",
          },
          {
            type: "table",
            headers: ["Layer", "Packages", "Responsibility"],
            rows: [
              ["L0 Interaction Spec", "`@arcships/office-interaction`", "Zero-dependency pure TS: cross-format reference schemas, `OfficeEditableSession`, parameter validation, and shared i18n strings"],
              ["L1 Format Cores", "`@arcships/docx-core` `@arcships/xlsx-core` `@arcships/pptx-core` `@arcships/ofd-core`", "Framework-agnostic: document models, WASM/Worker runtimes, file I/O, plus `./agent` and `./editor` subpaths"],
              ["L2 Agent Runtime", "`@arcships/office-agent`", "Framework-agnostic: in-memory session lifecycle, JSON-RPC / MCP tool surface, multi-LLM schema converters, and browser transports"],
              ["L3 Vue UI Components", "`@arcships/vue-ui` `@arcships/vue-docx` `@arcships/vue-xlsx` `@arcships/vue-pptx` `@arcships/vue-pdf` `@arcships/vue-ofd`", "Vue 3 full Viewers/Editors, bare document Surfaces, shared chrome, and reusable business widgets"],
            ],
          },
          {
            type: "callout",
            variant: "info",
            title: "Framework-Agnostic Headless Entries",
            text: "In Node.js, Web Workers, or background scripts, import `@arcships/docx-core/agent`, `@arcships/xlsx-core/agent`, `@arcships/pptx-core/editor`, `@arcships/ofd-core/agent`, or `@arcships/vue-pdf/headless` without pulling in Vue UI code.",
          },
        ],
      },
      {
        id: "extension-points",
        title: "Connecting to Your Host System",
        blocks: [
          {
            type: "p",
            text: "The suite focuses on rendering, editing, and interaction protocols while leaving clear extension points for the surrounding business workflows:",
          },
          {
            type: "table",
            headers: ["Workflow", "Key Interfaces / Callbacks", "Integration Pattern"],
            rows: [
              ["**AI chat & prompts**", "`@reference-confirm`, `toOpenAITools` / `toAnthropicTools` / `toGeminiTools`", "Attach user selection events to your chat input, pass converted tool schemas to your LLM SDK, and forward tool calls into the session"],
              ["**Cloud storage & uploads**", "`toBytes()`, `getDocxBytes()`, `saveBytesToLocal()`", "Use `saveBytesToLocal()` for local downloads; send exported `Uint8Array` / `ArrayBuffer` bytes directly to S3, OSS, or your API"],
              ["**OCR & layout overlays**", "`PdfVisualObjectProvider`, `DocxBlockHighlights`, `BoundingBoxCitations`", "Normalize coordinates returned by your OCR or layout-analysis backend and render them straight onto document pages"],
              ["**National-crypto CA seal verification**", "`verifyOfdSeals(doc, verifier)`, `:verify-seal-signature`", "Forward `sealBytes`, `signedValueBytes`, and `signatureXmlBytes` to your CA verification service and return the verification status"],
            ],
          },
        ],
      },
      {
        id: "design-system-v2",
        title: "Shared Design System and Icons",
        blocks: [
          {
            type: "p",
            text: "All five formats share Design System v2 so they feel like a single cohesive product inside one workbench:",
          },
          {
            type: "ul",
            items: [
              "**Hairline borders (0.5px) & neutral surfaces**: Toolbars, sidebars, and inspectors use neutral tones and `0.5px` dividers so visual focus stays on the document.",
              "**Five format accents**: Format colors appear sparingly on icons and active states — DOCX blue, XLSX green, PPTX orange, PDF red, and OFD seal red.",
              "**Shared chrome components**: `OfficeRibbon`, `OfficeNavPane`, `OfficeInspectorPane`, and `OfficeSelectionOverlay` standardize layout and keyboard shortcuts.",
              "**Unified icon system**: All UI icons render through `<OfficeIcon name=\"...\" />` from `@arcships/vue-ui` and can be swapped via `provideOfficeIcons`.",
            ],
          },
          {
            type: "p",
            text: "Visit [Theming & Icons](/#/docs/theming-icons) for the full list of color tokens and custom icon overrides.",
          },
          {
            type: "demo-card",
            title: "Explore Shared Chrome & UI Components",
            desc: "Browse Design System v2 primitives, toolbars, navigation panes, and inspector panels.",
            to: "/chrome",
            accent: "neutral",
            cta: "Open Chrome Demo",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 4. docx
  // =========================================================================
  {
    slug: "docx",
    group: "格式指南",
    title: "DOCX Guide",
    enTitle: "DOCX Guide",
    description:
      "Read-only preview for DOCX and ODT, smooth rich-text editing, tracked-changes and comment collaboration, and byte-preserving export.",
    accent: "docx",
    packages: ["@arcships/vue-docx", "@arcships/docx-core"],
    demoRoute: "/docx-editor",
    sections: [
      {
        id: "scenarios",
        title: "Common Use Cases",
        blocks: [
          {
            type: "ul",
            items: [
              "**Contract review & tracked changes**: Collaborate with humans or AI using tracked edits, threaded comment replies and resolution, and one-click accept/reject.",
              "**Batch template filling**: Replace structured content with `@arcships/docx-core/agent` or `DocxFormFieldDialog` while preserving original layout.",
              "**Online ODT preview**: Open `.odt` / `.ott` / `.odm` / `.fodt` files directly in paginated read-only mode.",
            ],
          },
        ],
      },
      {
        id: "components",
        title: "Three Core Components",
        blocks: [
          {
            type: "table",
            headers: ["Component", "Role", "Best For"],
            rows: [
              ["`DocxViewer`", "Full read-only viewer", "Toolbar, thumbnail sidebar, search, layout modes (`continuous`/`single`/`spread`), revision/comment display, and print"],
              ["`DocxEditor`", "Full editor", "Built-in formatting toolbar, horizontal ruler `DocxHorizontalRuler`, table tools, find & replace, comment author, and context menu"],
              ["`DocxDocumentSurface`", "Bare document canvas", "No toolbar or frame — renders paginated sheets and the comment margin only; ideal for custom shells and `@reference-confirm`"],
            ],
          },
          {
            type: "demo-card",
            title: "DOCX Editor Live Demo",
            desc: "Try Mirror input, the horizontal ruler, cross-paragraph selection, context menus, revisions, and comments.",
            to: "/docx-editor",
            accent: "docx",
            badge: "Editable",
            cta: "Open DOCX Editor",
          },
        ],
      },
      {
        id: "use-docx-editor",
        title: "External Control: useDocxEditor",
        blocks: [
          {
            type: "p",
            text: "Use `useDocxEditor()` to place save, undo/redo, revision display, and page setup controls outside the editor component. Editing uses Mirror mode: idle paragraphs stay accurately laid out as static DOM while the active paragraph uses a `<textarea>` for reliable IME input, and tables support multi-cell selection and inline editing.",
          },
          {
            type: "code",
            lang: "vue",
            title: "Controlled DocxEditor Example",
            code: `<script setup lang="ts">
import { ref } from "vue"
import { DocxEditor, useDocxEditor } from "@arcships/vue-docx"
import "@arcships/vue-docx/style.css"

const editorRef = ref<InstanceType<typeof DocxEditor> | null>(null)
const editor = useDocxEditor({
  historyMaxEntries: 100,
  historyMaxBytes: 32 * 1024 * 1024,
})

async function handleSave() {
  const bytes = await editor.getDocxBytes()
  console.log("Bytes ready to upload:", bytes.byteLength)
}

async function jumpToClause(bookmarkName: string) {
  await editorRef.value?.revealBookmark(bookmarkName)
}
</script>

<template>
  <button @click="editor.undo()">Undo</button>
  <button @click="editor.redo()">Redo</button>
  <button @click="jumpToClause('clause-liability')">Jump to Liability Clause</button>
  <button @click="handleSave">Export Bytes</button>
  <DocxEditor
    ref="editorRef"
    :editor="editor"
    :editable="true"
    :show-toolbar="true"
    :show-ruler="true"
    :show-find="true"
    :show-page-setup="true"
    :show-comment-tools="true"
    revision-display="balloons"
  />
</template>`,
          },
          {
            type: "ul",
            items: [
              "**`showRuler`**: Shows or hides the top horizontal ruler; dragging margins or indents reflows layout in real time.",
              "**`viewMode`**: Switches `DocxDocumentSurface` / `DocxViewer` between `continuous`, `single`, and `spread` (two-page side-by-side).",
              "**`revealBookmark(name)`**: Scrolls to and highlights a named bookmark via the component ref.",
            ],
          },
        ],
      },
      {
        id: "revisions-comments",
        title: "Revision Display and Comment Replies",
        blocks: [
          {
            type: "p",
            text: "`revisionDisplay` controls how tracked changes are rendered without discarding any underlying revision data:",
          },
          {
            type: "ul",
            items: [
              "**`balloons` (default)**: Moves deleted content into cards in the right margin so body text stays clean and readable.",
              "**`inline`**: Renders insertions (green underline) and deletions (red strikethrough) directly in the text flow for narrow viewports.",
              "**`none`**: Shows the final accepted text while keeping comment cards visible.",
            ],
          },
          {
            type: "p",
            text: "Comments support full CRUD and threading (`addComment` / `replyToComment` / `resolveComment` / `deleteComment`). Every action is individually undoable and writes back to `word/comments.xml`, `word/commentsExtended.xml`, and relationship parts on export.",
          },
        ],
      },
      {
        id: "runtime-and-export",
        title: "createDocxRuntime and Byte-Preserving Export",
        blocks: [
          {
            type: "p",
            text: "For headless usage, spin up a standalone Worker instance via `createDocxRuntime` from `@arcships/docx-core/runtime`. Configure file-size and safety caps with `limits`, and always call `runtime.dispose()` in a `finally` block.",
          },
          {
            type: "code",
            lang: "ts",
            title: "Standalone Runtime Parse & Export",
            code: `import { createDocxRuntime } from "@arcships/docx-core/runtime"
import { bundledDocxWasmUrl } from "@arcships/docx-core/wasm-url"
import { exportDocxBuffer } from "@arcships/docx-core"

const workerUrl = new URL("@arcships/docx-core/worker", import.meta.url)

const runtime = createDocxRuntime({
  wasmUrl: bundledDocxWasmUrl,
  createWorker: () => new Worker(workerUrl, { type: "module" }),
})

try {
  const result = await runtime.loadSource({ kind: "bytes", bytes })
  const exported = await exportDocxBuffer(result.model, result.basePackage, {
    maxExportMs: 30_000,
    onProgress: (p) => console.log("export progress:", p),
  })
  console.log("exported bytes:", exported.byteLength)
} finally {
  runtime.dispose()
}`,
          },
          {
            type: "p",
            text: "For AI editing workflows, `exportDocxBytePreserving` in `@arcships/docx-core/agent` rewrites only modified XML parts and keeps the rest of the original archive intact. See [Component API Reference](/#/docs/api-components) and [Composables & Runtime](/#/docs/api-composables-runtime) for full details.",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 5. xlsx
  // =========================================================================
  {
    slug: "xlsx",
    group: "格式指南",
    title: "XLSX Guide",
    enTitle: "XLSX Guide",
    description:
      "Built-in WASM formula engine supporting spreadsheet viewing, editing, charts and filtering, smooth large-sheet scrolling, and on-demand extensions.",
    accent: "xlsx",
    packages: ["@arcships/vue-xlsx", "@arcships/xlsx-core"],
    demoRoute: "/xlsx-editor",
    sections: [
      {
        id: "scenarios",
        title: "Common Use Cases",
        blocks: [
          {
            type: "ul",
            items: [
              "**Financial modeling**: Live recalculation for 500+ Excel formulas, color-coded reference highlights while editing formulas, Name Box navigation, and conditional formatting.",
              "**Online spreadsheet editing**: Insert/delete rows and columns, filter and sort, insert and edit charts, configure print page setup, and export back to the source workbook.",
              "**Smooth large-sheet viewing**: Parse in a background Worker, defer loading with `deferLoadingAboveBytes`, and render cells on Canvas for lag-free scrolling.",
            ],
          },
        ],
      },
      {
        id: "components-and-controller",
        title: "XlsxViewer and XlsxSheetSurface",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-xlsx` supports `.xlsx`, `.xls`, `.xlsb`, `.xlsm`, `.xltx`, `.xltm`, and `.csv`. Use `useXlsxViewerController()` to manage workbook state, selection, edit commands, and undo history, then pass it to `XlsxViewer` (full UI) or `XlsxSheetSurface` (bare grid canvas).",
          },
          {
            type: "callout",
            variant: "tip",
            accent: "xlsx",
            title: "One Component for Both Viewing and Editing",
            text: "`<XlsxViewer>` defaults to read-only viewer mode. Pass `chrome-variant=\"editor\"` and `:read-only=\"false\"` to switch to the full editor with toolbar and formula bar.",
          },
          {
            type: "code",
            lang: "vue",
            title: "XlsxViewer Editor Mode Example",
            code: `<script setup lang="ts">
import { XlsxViewer, useXlsxViewerController } from "@arcships/vue-xlsx"
import "@arcships/vue-xlsx/style.css"

const props = defineProps<{ bytes: ArrayBuffer }>()

const controller = useXlsxViewerController({
  file: props.bytes,
  fileName: "budget.xlsx",
  historyMaxEntries: 100,
  historyMaxBytes: 32 * 1024 * 1024,
})
</script>

<template>
  <XlsxViewer
    :controller="controller"
    chrome-variant="editor"
    :read-only="false"
    render-mode="canvas"
    height="760px"
    @tab-change="(tab) => console.log('Switched to:', tab.name)"
  />
</template>`,
          },
          {
            type: "demo-card",
            title: "XLSX Editor Live Demo",
            desc: "Try the formula bar, row/column editing, filtering and sorting, chart editing, pivot table preview, and inspector pane.",
            to: "/xlsx-editor",
            accent: "xlsx",
            badge: "Editable",
            cta: "Open XLSX Editor",
          },
        ],
      },
      {
        id: "editing-features",
        title: "Canvas / DOM Modes and Core Features",
        blocks: [
          {
            type: "ul",
            items: [
              "**Seamless Canvas / DOM switching**: Default `render-mode=\"canvas\"` delivers fast scrolling on huge sheets. Switch to `render-mode=\"dom\"` to emit real `role=\"gridcell\"` elements for browser find and screen readers without losing selection or scroll position.",
              "**AutoFilter & sorting**: Call `controller.applyAutoFilterValues()`, `controller.clearAutoFilter()`, and `controller.sortAutoFilter()`. Changes round-trip cleanly to `<autoFilter>` on export.",
              "**Charts & source-range highlights**: Supports classic `<c:style>` palettes, dual-axis combo charts, overlaid shapes, and image fills; selecting a chart highlights its referenced data ranges.",
              "**Pivot tables & slicers**: Preview cached pivot table results (`controller.pivotTables`) and slicer cards while preserving the original definitions on export.",
              "**Page setup & print**: Use `XlsxPageSetupDialog` or `controller.setPageSetup()` to update orientation, scaling, margins, gridlines, and print area as a single undoable step.",
            ],
          },
        ],
      },
      {
        id: "optional-subpaths",
        title: "On-Demand Subpaths: /chart, /map, /webgl",
        blocks: [
          {
            type: "p",
            text: "Heavy chart geometry, map rendering, and WebGL extensions are split into optional subpaths so they don't bloat your initial bundle:",
          },
          {
            type: "code",
            lang: "ts",
            title: "Import Optional Extensions on Demand",
            code: `import {
  XLSX_CHART_GEOMETRY_PROVIDER_ID,
  computeXlsxChartGeometry,
  createXlsxChartGeometryProvider,
} from "@arcships/vue-xlsx/chart"
import "@arcships/vue-xlsx/map"
import "@arcships/vue-xlsx/webgl"

console.log(
  XLSX_CHART_GEOMETRY_PROVIDER_ID,
  computeXlsxChartGeometry,
  createXlsxChartGeometryProvider,
)`,
          },
        ],
      },
      {
        id: "wasm-and-runtime",
        title: "Worker Isolation and Preserving .xlsm Macros",
        blocks: [
          {
            type: "p",
            text: "Use `createXlsxRuntime` to spin up an isolated Worker bound to the bundled `bundledXlsxWasmUrl`. When opening macro-enabled `.xlsm` workbooks, export preserves `xl/vbaProject.bin`, `customXml/**`, macro `Content-Type`s, and `codeName` attributes by default. To inspect or remove macro scripts, use the `listScripts`, `readScript`, and `stripScripts` tools from `@arcships/office-agent`.",
          },
          {
            type: "code",
            lang: "ts",
            title: "createXlsxRuntime Isolation Example",
            code: `import { createXlsxRuntime } from "@arcships/xlsx-core/runtime"
import { bundledXlsxWasmUrl } from "@arcships/xlsx-core/wasm-url"

const workerUrl = new URL("@arcships/xlsx-core/worker", import.meta.url)

const runtime = createXlsxRuntime({
  wasmSource: bundledXlsxWasmUrl,
  createWorker: () => new Worker(workerUrl, { type: "module" }),
})

try {
  const client = runtime.createWorkerClient()
  console.log("Worker client ready:", Boolean(client))
} finally {
  runtime.dispose()
}`,
          },
          {
            type: "p",
            text: "See [Component API Reference](/#/docs/api-components) and [Composables & Runtime](/#/docs/api-composables-runtime) for full API details.",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 6. pptx
  // =========================================================================
  {
    slug: "pptx",
    group: "格式指南",
    title: "PPTX Guide",
    enTitle: "PPTX Guide",
    description:
      "Slide browsing, fullscreen presentation, speaker notes, custom players, and online editing with byte-preserving export.",
    accent: "pptx",
    packages: ["@arcships/vue-pptx", "@arcships/pptx-core"],
    demoRoute: "/pptx-editor",
    sections: [
      {
        id: "scenarios",
        title: "Common Use Cases",
        blocks: [
          {
            type: "ul",
            items: [
              "**Courseware & pitch deck playback**: A minimal bottom control bar keeps the focus on slides, and fullscreen projects only the clean audience canvas.",
              "**Speaker notes**: Set `:show-notes=\"true\"` in `mode=\"present\"` to show current slide notes, a next-slide thumbnail (automatically skipping hidden slides), and a timer.",
              "**Custom players**: Pair `PptxStage` with `usePptxDocument` and `usePptxPlayback` to embed slide playback inside your own UI.",
              "**Online editing & export**: Edit text and shapes with `PptxEditor`, snap alignment guides, undoable operation logs, and byte-preserving export.",
            ],
          },
        ],
      },
      {
        id: "modes-and-components",
        title: "Three Core Components",
        blocks: [
          {
            type: "table",
            headers: ["Component / Entry", "Purpose", "Highlights"],
            rows: [
              ["`PptxViewer`", "Browse & present viewer", "Switch between `mode=\"browse\"` (vertical scroll / grid sorter) and `mode=\"present\"` (single-slide playback)"],
              ["`PptxEditor`", "Online editor", "Built on `@arcships/pptx-core/editor` and undoable `PptxOpLog`, with instant switch to present preview"],
              ["`PptxStage`", "Bare slide canvas", "No toolbar or frame; pair with `usePptxDocument` and `usePptxPlayback` for custom players"],
            ],
          },
          {
            type: "demo-card",
            title: "PPTX Editor Live Demo",
            desc: "Try slide editing, alignment guides, surgical byte-preserving export, and the fullscreen presentation bar.",
            to: "/pptx-editor",
            accent: "pptx",
            badge: "Editable",
            cta: "Open PPTX Editor",
          },
        ],
      },
      {
        id: "present-and-media",
        title: "Fullscreen Playback, External Media Policy, and Transitions",
        blocks: [
          {
            type: "ul",
            items: [
              "**Audience-only fullscreen**: Calling `enterFullscreen()` on the component ref puts only the slide stage in fullscreen while keeping toolbars, thumbnails, and notes inside your host page.",
              "**Slide sorter grid**: `viewMode=\"sorter\"` virtualizes the thumbnail grid so large decks stay smooth on desktop and mobile.",
              "**External media allowlisting**: Enable `externalMedia=\"allowed\"` with an `externalMediaUrlPolicy` allowlist to control which external audio/video URLs can load.",
              "**Transition capability report**: `capabilityReport` reports per-slide support for transitions (such as `cut`/`fade`/`push`/`cover`/`uncover`/`wipe`/`split`) so you can surface fallbacks for complex 3D effects.",
            ],
          },
        ],
      },
      {
        id: "minimal-composition",
        title: "Custom Player: PptxStage + usePptxDocument + usePptxPlayback",
        blocks: [
          {
            type: "p",
            text: "Bind both composables to `<PptxStage>` to build custom transport controls, progress indicators, and keyboard shortcuts:",
          },
          {
            type: "code",
            lang: "vue",
            title: "CustomPptxPlayer.vue",
            code: `<script setup lang="ts">
import { ref } from "vue"
import {
  PptxStage,
  usePptxDocument,
  usePptxPlayback,
  type PptxStageExpose,
} from "@arcships/vue-pptx"
import "@arcships/vue-pptx/style.css"

const props = defineProps<{ source: ArrayBuffer }>()
const stageRef = ref<PptxStageExpose | null>(null)

const doc = usePptxDocument(() => stageRef.value?.element ?? null, {
  source: () => props.source,
  session: { renderMode: "slide" },
})

const playback = usePptxPlayback(doc, {
  autoplay: true,
})
</script>

<template>
  <div>
    <PptxStage ref="stageRef" style="height: 540px" />
    <div class="controls">
      <button @click="playback.previous()">Previous</button>
      <button @click="playback.next()">Next</button>
      <button @click="playback.goToSlide(0)">First Slide</button>
      <button @click="playback.pause()">Pause</button>
      <button @click="playback.resume()">Resume</button>
    </div>
  </div>
</template>`,
          },
          {
            type: "callout",
            variant: "tip",
            accent: "pptx",
            title: "Always Jump Slides via playback.goToSlide()",
            text: "In `renderMode: \"slide\"`, calling `playback.goToSlide(index)` keeps the active slide index and animation step counter in sync.",
          },
          {
            type: "p",
            text: "See [Component API Reference](/#/docs/api-components) and [Composables & Runtime](/#/docs/api-composables-runtime) for full API details.",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 7. pdf
  // =========================================================================
  {
    slug: "pdf",
    group: "格式指南",
    title: "PDF Guide",
    enTitle: "PDF Guide",
    description:
      "High-DPI rendering powered by PDFium WASM with character-accurate text selection, annotation and true redaction, form filling, password unlock, and headless batch processing.",
    accent: "pdf",
    packages: ["@arcships/vue-pdf"],
    demoRoute: "/pdf-editor",
    sections: [
      {
        id: "scenarios",
        title: "Common Use Cases",
        blocks: [
          {
            type: "ul",
            items: [
              "**Contract highlighting & annotation**: Supports highlight, underline, text box, shape/stamp, and freehand ink annotations synced with the right-hand list.",
              "**True content redaction**: After marking and applying redaction regions, underlying content is permanently removed rather than masked with a black rectangle.",
              "**Online AcroForm filling**: Fill text fields, checkboxes, radio buttons, and dropdowns and save back into the PDF.",
              "**Password unlock & iWork preview**: Open encrypted files via the `:on-password` callback, and extract embedded preview PDFs from `.pages` / `.numbers` / `.key` files.",
            ],
          },
        ],
      },
      {
        id: "components",
        title: "Viewer, Editor, Surface, and Headless Entry",
        blocks: [
          {
            type: "table",
            headers: ["Component / Subpath", "Role", "Key Capabilities"],
            rows: [
              ["`PdfViewer`", "Full read-only viewer", "Toolbar, `single`/`continuous`/`spread` layouts, thumbnails/bookmarks, search, rotate, download, print, and password callback"],
              ["`PdfEditor`", "Interactive editor", "Highlights, text boxes, shapes/stamps, redaction marking & apply, form filling, security info panel, fullscreen, and incremental save"],
              ["`PdfSurface`", "Bare document canvas", "Frameless by default (pass `:show-toolbar=\"true\"` to enable chrome), with built-in bookmarks and thumbnail rail"],
              ["`@arcships/vue-pdf/headless`", "Framework-agnostic headless entry", "`createHeadlessPdfAgentSession`, `PDF_AGENT_TOOLS`, `bundledPdfiumWasmUrl`"],
            ],
          },
          {
            type: "demo-card",
            title: "PDF Editor Live Demo",
            desc: "Try highlight and text-box annotations, true redaction, search navigation, security info dialog, fullscreen, and incremental save.",
            to: "/pdf-editor",
            accent: "pdf",
            badge: "PDFium WASM",
            cta: "Open PDF Editor",
          },
        ],
      },
      {
        id: "viewer-setup",
        title: "PdfViewer Setup: Password Callback, URL Policy, and 50 MiB Limit",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-pdf` bundles `pdfium.wasm` (or override it via `pdfiumWasmUrl` with your own hosted URL). A transparent text layer sits over each crisp rendered page for character-accurate selection, copy, screen readers, and CJK fallback. The default file-size limit `DEFAULT_PDF_MAX_FILE_SIZE` is **50 MiB** and can be customized via `:max-file-size`.",
          },
          {
            type: "code",
            lang: "vue",
            title: "Complete PdfViewer Integration Example",
            code: `<script setup lang="ts">
import { PdfViewer, type PdfLoadError } from "@arcships/vue-pdf"
import "@arcships/vue-pdf/style.css"

function handleError(err: PdfLoadError) {
  if (err.code === "PDF_TOO_LARGE") {
    console.warn(\`File exceeds limit: \${err.actual} > \${err.allowed}\`)
  } else if (err.code === "ENCRYPTED") {
    console.warn("Please provide the document password")
  } else {
    console.error(err.code, err.message)
  }
}

async function promptPassword() {
  return window.prompt("Enter PDF password") ?? undefined
}
</script>

<template>
  <PdfViewer
    :source="{ kind: 'url', url: 'https://example.com/report.pdf' }"
    :url-policy="{ allowedProtocols: ['https:'], allowedOrigins: ['https://example.com'] }"
    :max-file-size="50 * 1024 * 1024"
    :on-password="promptPassword"
    :show-toolbar="true"
    default-page-layout="continuous"
    @document-load-error="handleError"
  />
</template>`,
          },
        ],
      },
      {
        id: "save-and-headless",
        title: "Incremental Save and Headless Batch Processing",
        blocks: [
          {
            type: "p",
            text: "Saving supports both `incremental` (appends updates while keeping existing object references intact) and `rewrite` (rebuilds the file). For UI-less batch jobs (extracting text, adding highlights, generating copies), import `@arcships/vue-pdf/headless` directly:",
          },
          {
            type: "code",
            lang: "ts",
            title: "Headless PDF Batch Processing",
            code: `import {
  bundledPdfiumWasmUrl,
  createHeadlessPdfAgentSession,
} from "@arcships/vue-pdf/headless"

const session = await createHeadlessPdfAgentSession(pdfBytes, {
  fileName: "contract.pdf",
  wasmUrl: bundledPdfiumWasmUrl,
  defaultMode: "direct",
})

try {
  console.log("Page count:", session.document.pageCount)
  const exported = await session.toBytes({ mode: "incremental" })
  console.log("Output bytes:", exported.byteLength)
} finally {
  await session.dispose()
}`,
          },
          {
            type: "p",
            text: "See [Component API Reference](/#/docs/api-components) and [Composables & Runtime](/#/docs/api-composables-runtime) for full API details.",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 8. ofd
  // =========================================================================
  {
    slug: "ofd",
    group: "格式指南",
    title: "OFD Guide",
    enTitle: "OFD Guide",
    description:
      "GB/T 33190-2016 and GB/T 38540-2020 fixed-layout parsing, electronic seal verification hooks, signature-preserving save, and PDF export.",
    accent: "ofd",
    badge: "GB/T 33190",
    packages: ["@arcships/vue-ofd", "@arcships/ofd-core"],
    demoRoute: "/ofd-editor",
    sections: [
      {
        id: "scenarios",
        title: "Common Use Cases",
        blocks: [
          {
            type: "ul",
            items: [
              "**Electronic invoice parsing**: Read `CustomTags` semantic metadata, document outlines, and attachments directly for expense workflows.",
              "**Official document rendering & annotation**: Accurately renders template pages, CTM transforms, clip paths, `CGTransform` glyph mappings, and seal images.",
              "**Enterprise national-crypto CA verification**: Pass ASN.1 seal bytes to your existing CA verification service through `verifyOfdSeals(doc, verifier)`.",
              "**Client-side PDF conversion**: Call `exportOfdAsPdf()` directly in the browser to generate standard PDF 1.4, optionally embedding a CJK TrueType font.",
            ],
          },
        ],
      },
      {
        id: "components",
        title: "Core Components and Headless Entry",
        blocks: [
          {
            type: "table",
            headers: ["Entry Point", "Role", "Notes"],
            rows: [
              ["`OfdViewer`", "OFD read-only viewer", "Zoom, paging, search, outline & `CustomTags`, attachments and seals pane, PDF export"],
              ["`OfdEditor`", "OFD online editor", "Inline text editing, annotations, Stamp and Sign dialogs, undo/redo"],
              ["`OfdPageCanvas`", "Single-page canvas", "Renders template pages, CTM transforms, Clip, `CGTransform`, and seal images"],
              ["`@arcships/ofd-core/agent`", "Framework-agnostic session entry", "`createOfdAgentSession`, `openOfdAgentSession`, `OFD_AGENT_TOOLS`"],
            ],
          },
          {
            type: "demo-card",
            title: "OFD Editor Live Demo",
            desc: "Try e-invoice/official document preview, seal inspection, Stamp and Sign dialogs, and one-click PDF export.",
            to: "/ofd-editor",
            accent: "ofd",
            badge: "GB Standard",
            cta: "Open OFD Editor",
          },
        ],
      },
      {
        id: "seal-verification",
        title: "CA Seal Verification: verifyOfdSeals",
        blocks: [
          {
            type: "p",
            text: "By default, `parseOfdBytes()` only parses the ASN.1 DER `SESeal` structure (signer, seal name, validity period, digest, and seal image), reported as `structural-only`. To verify cryptographic validity, call `verifyOfdSeals(doc, verifier)` or pass `:verify-seal-signature` to `<OfdViewer>` / `<OfdEditor>` to delegate bytes to your CA service:",
          },
          {
            type: "code",
            lang: "ts",
            title: "Integrate Your Own CA Verification Service",
            code: `import { parseOfdBytes, verifyOfdSeals } from "@arcships/ofd-core"

const doc = parseOfdBytes(ofdBytes)

const results = await verifyOfdSeals(doc, async ({
  seal,
  sealBytes,
  signedValueBytes,
}) => {
  const res = await fetch("/api/verify-ofd-seal", {
    method: "POST",
    body: JSON.stringify({
      signId: seal.signId,
      hasSeal: Boolean(sealBytes),
      hasSignedValue: Boolean(signedValueBytes),
    }),
  })
  const data = await res.json()
  return {
    status: data.valid ? "valid" : "invalid",
    signerName: data.signerName,
    reason: data.reason,
  }
})

console.log(results)`,
          },
        ],
      },
      {
        id: "save-and-pdf-export",
        title: "Signature-Preserving Incremental Save and PDF Export",
        blocks: [
          {
            type: "p",
            text: "Saving with `mode: \"incremental\"` protects the content hashes of existing electronic seals. Calling `exportOfdAsPdf(doc, { cjkFontBytes })` generates standard PDF directly in the browser; pass a TrueType CJK font for consistent glyph rendering across devices.",
          },
          {
            type: "code",
            lang: "ts",
            title: "Edit, Incremental Save, and Export PDF",
            code: `import {
  createOfdDocumentModel,
  exportOfdAsPdf,
  exportOfdBytes,
  parseOfdBytes,
} from "@arcships/ofd-core"

const doc = parseOfdBytes(ofdBytes)
const model = createOfdDocumentModel(doc)

model.addAnnotation({
  type: "Comment",
  pageIndex: 0,
  boundaryMm: { x: 12, y: 14, width: 48, height: 10 },
  remark: "Please verify invoice total",
})

// Incremental save preserves existing seal integrity
const savedOfd = exportOfdBytes(model.document, { mode: "incremental" })

// Export standard PDF (optionally pass your own TTF CJK font)
const pdfBytes = exportOfdAsPdf(doc, {
  cjkFontBytes: optionalTtfBytes,
})

console.log(savedOfd.byteLength, pdfBytes.byteLength)`,
          },
          {
            type: "p",
            text: "See [Component API Reference](/#/docs/api-components) and [Composables & Runtime](/#/docs/api-composables-runtime) for full API details.",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 9. formats
  // =========================================================================
  {
    slug: "formats",
    group: "格式指南",
    title: "Format Support",
    enTitle: "Format Support",
    description:
      "Supported file formats, magic-byte detection when extensions are wrong, and how to guide users on encrypted or corrupt files.",
    accent: "neutral",
    badge: "50+ Formats",
    sections: [
      {
        id: "magic-first",
        title: "Content-First Format Detection",
        blocks: [
          {
            type: "p",
            text: "Uploaded filenames often have misleading or missing extensions — such as a `.docx` renamed to `.wps` or a file with no extension at all. On open, the detector inspects the leading file bytes rather than trusting the extension alone.",
          },
          {
            type: "ol",
            items: [
              "**Step 1 — Inspect ZIP container entries (magic `50 4B 03 04`)**: Check for `[Content_Types].xml` (OOXML), `OFD.xml` (GB OFD), `mimetype` (ODF), or `QuickLook/Preview.pdf` (Apple iWork).",
              "**Step 2 — Check PDF header (`%PDF-`)**: Route straight to the PDF viewer or headless session.",
              "**Step 3 — Inspect legacy Office CFB compounds (magic `D0 CF 11 E0 A1 B1 1A E1`)**: Inspect internal streams to distinguish Word (`.doc`/`.wps`/`.wpt`), Excel (`.xls`/`.et`/`.ett`), and PowerPoint (`.ppt`/`.dps`/`.dpt`), and flag encryption or DRM.",
              "**Step 4 — Check text, XML, and HTML headers**: Detect cloud document pointer JSON, `{\\rtf`, `MIME-Version` MHTML, Office 2003 XML, `.fodt`, HTML `<table>`, and CSV/TSV.",
              "**Step 5 — Fall back to extension and MIME type**: Only used when magic-byte sniffing is inconclusive.",
            ],
          },
        ],
      },
      {
        id: "supported-matrix",
        title: "Supported Formats (50+ Extensions)",
        blocks: [
          {
            type: "table",
            headers: ["Target Engine", "Supported Extensions / Types", "Support Level"],
            rows: [
              ["DOCX", "`.docx` `.docm` `.dotx` `.dotm`", "Full view, edit, tracked changes, and comments; export rewrites only modified parts while preserving the rest"],
              ["DOCX (compatibility)", "`.odt` `.ott` `.odm` `.otm` `.oth` `.fodt` `.doc` `.dot` `.wps` `.wpt` `.rtf` `.mht` `.mhtml` `word-xml-2003`", "Content-first detection; built-in read-only ODF support; legacy formats detected and routable into conversion pipelines"],
              ["XLSX", "`.xlsx` `.xlsm` `.xlsb` `.xltx` `.xltm` `.xls` `.csv`", "Full view, edit, WASM formulas, and charts; `.xlsm` preserves VBA macros by default"],
              ["XLSX (compatibility)", "`.xlt` `.et` `.ett` `.ods` `.ots` `.tsv` `.tab` `html-xls` `excel-xml-2003`", "Content-first detection; `CsvViewer` provides fast read-only preview for large CSV/TSV files"],
              ["PPTX", "`.pptx` `.pptm` `.ppsx` `.ppsm` `.potx` `.potm`", "Full browse, present, speaker notes, editing, and byte-preserving export"],
              ["PPTX (compatibility)", "`.ppt` `.pps` `.pot` `.dps` `.dpt` `.odp` `.otp`", "Content-first detection and unified routing"],
              ["PDF", "`.pdf`", "PDFium WASM rendering, character-accurate selection, annotations, true redaction, incremental and rewrite saves"],
              ["PDF (iWork preview)", "`.pages` `.numbers` `.key`", "Extracts the embedded `QuickLook/Preview.pdf` for preview"],
              ["OFD", "`.ofd`", "GB/T 33190 parsing, rendering, online editing, signature-preserving incremental save, PDF export, and CA verification hooks"],
            ],
          },
        ],
      },
      {
        id: "error-codes",
        title: "Handling Unreadable or Protected Files",
        blocks: [
          {
            type: "p",
            text: "When a file is encrypted, corrupt, DRM-protected, or just a cloud shortcut, the detector returns an `OfficeLoadError` with an explicit `code` so you can show actionable guidance:",
          },
          {
            type: "table",
            headers: ["Error Code", "When It Happens", "Recommended User Message"],
            rows: [
              ["`WPS_CLOUD_POINTER`", "`.kdoc`/`.ksheet`/`.kslide` or a cloud placeholder containing `kso_cloud_doc`", "Explain that this is a cloud link, not the file contents; ask the user to save a local copy in WPS and re-upload"],
              ["`PASSWORD_REQUIRED`", "Legacy Office or OOXML file containing `EncryptedPackage` / `EncryptionInfo`", "Prompt for the document password or ask the user to upload an unlocked copy"],
              ["`UNSUPPORTED_DRM`", "Vendor DRM or rights-management metadata detected", "Explain that the file is DRM-protected and cannot be opened directly; ask for an unrestricted export"],
              ["`CORRUPT_CFB`", "Malformed legacy Office compound file structure", "Explain that the file may be truncated or corrupt; ask the user to re-download or re-upload it"],
              ["`IWORK_PREVIEW_PDF_MISSING`", "Apple iWork `.pages`/`.numbers`/`.key` missing `QuickLook/Preview.pdf`", "Ask the user to re-save with preview included or export directly as PDF from Pages/Numbers/Keynote"],
            ],
          },
        ],
      },
    ],
  },
]
