import type { DocPageDef } from "../types"

export const INTRO_AND_FORMAT_DOCS: DocPageDef[] = [
  // =========================================================================
  // 1. getting-started
  // =========================================================================
  {
    slug: "getting-started",
    group: "开始",
    title: "快速上手",
    enTitle: "Getting Started",
    description:
      "5 分钟按需安装需要的 npm 包，把五种文档的查看、编辑和 AI 会话接进你的 Vue 3 项目。",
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
        title: "按需选包",
        blocks: [
          {
            type: "p",
            text: "Agentic Office UI `v0.11.0` 一共拆成 12 个 npm 包。需要什么格式就装什么包，不必全装。Vue 组件包要求 Vue 3（`>=3.2.25 <4`）。",
          },
          {
            type: "table",
            headers: ["你想做什么", "需要安装的包", "常用入口"],
            rows: [
              ["查看 / 编辑 DOCX", "`@arcships/vue-docx` `@arcships/docx-core`", "`DocxViewer`、`DocxEditor`、`useDocxEditor`"],
              ["查看 / 编辑 XLSX 与公式", "`@arcships/vue-xlsx` `@arcships/xlsx-core`", "`XlsxViewer`、`XlsxSheetSurface`、`useXlsxViewerController`"],
              ["浏览 / 放映 / 编辑 PPTX", "`@arcships/vue-pptx` `@arcships/pptx-core`", "`PptxViewer`、`PptxEditor`、`PptxStage`"],
              ["查看 / 批注 / 脱敏 PDF", "`@arcships/vue-pdf`", "`PdfViewer`、`PdfEditor`、`PdfSurface`"],
              ["查看 / 编辑 / 验签 OFD", "`@arcships/vue-ofd` `@arcships/ofd-core`", "`OfdViewer`、`OfdEditor`、`verifyOfdSeals`"],
              ["跨格式选区和对象引用", "`@arcships/office-interaction`", "`OfficeObjectReference`、`OfficeEditableSession`"],
              ["不带界面的 Agent 与 MCP 接入", "`@arcships/office-agent`", "`createOfficeAgentRuntime`、`openOfficeSession`"],
              ["通用工具栏、主题、图标与业务组件", "`@arcships/vue-ui`", "`OfficeThemeProvider`、`OfficeIcon`、`CsvViewer`、`FileSystem`"],
            ],
          },
          {
            type: "callout",
            variant: "info",
            title: "WASM 已经内置在包里",
            text: "XLSX 公式引擎、DOCX 和 PDF 所需的 WASM 文件都随各自的 npm 包一起发布，装完就能直接跑，不用自己下载或部署。",
          },
        ],
      },
      {
        id: "install",
        title: "安装依赖",
        blocks: [
          {
            type: "p",
            text: "下面以 DOCX 编辑为例，装上核心包、Vue 组件包和通用 UI 主题包。要接入其他格式，对照上面的表格换掉包名就行。",
          },
          {
            type: "install",
            title: "安装核心与 Vue 包",
            packages: ["@arcships/vue-docx", "@arcships/docx-core", "@arcships/vue-ui"],
          },
          {
            type: "install",
            title: "可选：需要 AI Agent 会话时再装",
            packages: ["@arcships/office-agent", "@arcships/office-interaction"],
          },
        ],
      },
      {
        id: "styles",
        title: "引入样式和主题变量",
        blocks: [
          {
            type: "p",
            text: "在入口文件里引入你用到的格式包 `./style.css`，再加上 `@arcships/vue-ui/style.css` 和 `@arcships/vue-ui/theme.css`，就能启用 `light` / `dark` / `system` 主题、细边框（0.5px）和 `OfficeIcon` 图标。",
          },
          {
            type: "code",
            lang: "ts",
            title: "src/main.ts",
            code: `import { createApp } from "vue"
import App from "./App.vue"

// 按需引入使用到的格式样式
import "@arcships/vue-docx/style.css"
import "@arcships/vue-xlsx/style.css"
import "@arcships/vue-pptx/style.css"
import "@arcships/vue-pdf/style.css"
import "@arcships/vue-ofd/style.css"

// 基础样式与主题变量
import "@arcships/vue-ui/style.css"
import "@arcships/vue-ui/theme.css"

createApp(App).mount("#app")`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "自带打印样式",
            text: "所有查看器都内置了 `@media print` 规则。调用浏览器打印时会自动隐藏工具栏、侧栏和状态栏，并按文档页面尺寸分页输出。",
          },
        ],
      },
      {
        id: "minimal-example",
        title: "最小的 Vue 3 示例",
        blocks: [
          {
            type: "p",
            text: "把读取到的 `ArrayBuffer` 传给 `<DocxViewer>`，页面就能直接展示分页、缩略图、搜索、修订和批注，也支持打印。",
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
        title: "Viewer、Editor 和 Surface 怎么选",
        blocks: [
          {
            type: "p",
            text: "每种格式都准备了三档组件，从开箱即用到完全自己画工具栏都有：",
          },
          {
            type: "table",
            headers: ["组件类型", "代表组件", "自带的界面", "适合什么场景"],
            rows: [
              ["**Viewer（只读查看）**", "`DocxViewer`、`XlsxViewer`、`PptxViewer`、`PdfViewer`、`OfdViewer`", "工具栏、搜索、缩放、缩略图/目录、打印", "文档预览页、审批阅览、知识库阅读"],
              ["**Editor（可编辑）**", "`DocxEditor`、`XlsxViewer`（`chrome-variant=\"editor\"`）、`PptxEditor`、`PdfEditor`、`OfdEditor`", "完整工具栏、右侧属性面板、撤销重做、导出", "在线文档编辑、财务试算、合同批注脱敏、电子签章"],
              ["**Surface（纯文档画布）**", "`DocxDocumentSurface`、`XlsxSheetSurface`、`PptxStage`、`PdfSurface`、`OfdPageCanvas`", "没有工具栏和外框，只有文档内容", "自己写顶栏的工作台、AI 对话分屏、嵌入式预览卡片"],
            ],
          },
        ],
      },
      {
        id: "worker-wasm",
        title: "Vite 打包 WASM 和 Worker 的写法",
        blocks: [
          {
            type: "p",
            text: "DOCX、XLSX 和 PDF 的 WASM 文件和 Worker 脚本都通过 npm 包的 `exports` 子路径直接导出。建议用下面这些静态引用方式，让 Vite 5/6/7 自动帮你处理路径和文件哈希：",
          },
          {
            type: "ul",
            items: [
              "**DOCX**：从 `@arcships/docx-core/wasm-url` 引入 `bundledDocxWasmUrl`，Worker 用 `new URL(\"@arcships/docx-core/worker\", import.meta.url)`。",
              "**XLSX**：从 `@arcships/xlsx-core/wasm-url` 引入 `bundledXlsxWasmUrl`，Worker 用 `new URL(\"@arcships/xlsx-core/worker\", import.meta.url)`。",
              "**PDF**：从 `@arcships/vue-pdf` 或 `@arcships/vue-pdf/headless` 引入 `bundledPdfiumWasmUrl`。",
              "**记得释放资源**：直接用高层组件时，内部 Worker 和 `ObjectURL` 会自动清理；如果你手动创建了 Runtime 并通过 `:runtime` 传进去，组件卸载时记得调一下 `runtime.dispose()`。",
            ],
          },
          {
            type: "p",
            text: "接下来可以看看 [常见场景与示例](/#/docs/scenarios-recipes) 里的 6 个实战写法，或者去 [组件 API 参考](/#/docs/api-components) 查完整的 props 和事件说明。",
          },
          {
            type: "demo-card",
            title: "Agent Workspace 在线工作台",
            desc: "在一个页面里同时打开五种格式，体验选区引用、修改对比审阅和 AI 工具调用。",
            to: "/agent-workspace",
            accent: "neutral",
            badge: "推荐体验",
            cta: "进入 Agent 工作台",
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
    title: "常见场景与示例",
    enTitle: "Usage Scenarios & Recipes",
    description:
      "6 个可以直接照着改的实战示例：AI 审稿、多格式工作台、自定义工具栏、大文件按需加载、暗色主题打印和跨页面连接 Agent。",
    accent: "neutral",
    badge: "实战指南",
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
        title: "场景 1：AI 审稿和确认修改",
        blocks: [
          {
            type: "p",
            text: "用户选中文档里的某段话后，监听 `@reference-confirm` 把引用放进你的 AI 对话框。AI 返回修改建议时，用 `useDocxAgentSession` 的 `review` 模式写入文档，页面会直接显示成 `w:ins`/`w:del` 修订标记。用户确认接受后，调 `toBytes()` 导出并上传给后端。",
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
  // 把引用放到你自己的 AI 对话框里（比如固定在输入框上方）
  activeRef.value = event
}

async function proposeRevision(nodeIndex: number, replacement: string) {
  await session.applyAgentTransaction(
    {
      description: "统一违约金条款表述",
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
    <button @click="proposeRevision(2, '违约方应按合同总额的 5% 支付违约金。')">生成修订提案</button>
    <button @click="session.acceptAllProposals()">全部接受 ({{ session.pendingProposals.value.length }})</button>
    <button @click="session.rejectAllProposals()">全部拒绝</button>
    <button @click="commitAndUpload">保存并上传</button>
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
            title: "后台脚本里也能这样用",
            text: "如果是在 Worker 或 Node.js 后台脚本里批量处理文件，可以用 `openOfficeSession(bytes, { fileName: \"contract.docx\", loaders })` 创建接口完全一致的会话。具体用法见 [Office Agent 指南](/#/docs/office-agent)。",
          },
        ],
      },
      {
        id: "recipe-multi-format-workbench",
        title: "场景 2：用 FileSystem 搭一个多格式文档工作台",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-ui` 的 `<FileSystem>` 自带文件夹树和四种视图模式。只要在 `#preview` 插槽里按后缀名判断，就能把 DOCX、XLSX、PPTX、PDF、OFD 和 CSV 预览都接进来。",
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
        title: "场景 3：用纯文档画布配你自己的工具栏",
        blocks: [
          {
            type: "p",
            text: "如果你的页面已经有一套统一的顶栏（比如协作系统自己的菜单栏），可以只放 `Surface` 或 `PptxStage` 这种没有外框的画布，把撤销、重做、缩放、翻页和保存按钮都放在你自己的顶栏里。",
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
    <button @click="playback.previous()">上一页</button>
    <span>第 {{ doc.activeIndex.value + 1 }} 页</span>
    <button @click="playback.next()">下一页</button>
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
        title: "场景 4：大文档优化和按需分包",
        blocks: [
          {
            type: "p",
            text: "配合 Vue 的 `defineAsyncComponent` 按格式懒加载，再把 XLSX 的图表/地图/WebGL 扩展按需引入，大文件用 `deferLoadingAboveBytes` 延迟解析，首屏体积和流畅度都会好很多。",
          },
          {
            type: "code",
            lang: "ts",
            title: "lazy-office-loaders.ts",
            code: `import { defineAsyncComponent } from "vue"
import { useXlsxViewerController } from "@arcships/vue-xlsx"
import { createXlsxRuntime } from "@arcships/xlsx-core/runtime"
import { bundledXlsxWasmUrl } from "@arcships/xlsx-core/wasm-url"

// 1. 按格式异步分包，仅在用户打开对应格式时加载
export const AsyncDocxEditor = defineAsyncComponent(
  () => import("@arcships/vue-docx").then((m) => m.DocxEditor),
)
export const AsyncPdfEditor = defineAsyncComponent(
  () => import("@arcships/vue-pdf").then((m) => m.PdfEditor),
)

// 2. 重型图表 / 地图 / WebGL 按需动态引入
export async function loadXlsxChartGeometry() {
  return import("@arcships/vue-xlsx/chart")
}

// 3. 实例级 Worker 隔离 + 超过 10 MiB 延迟解析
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
              "**XLSX 切换 Canvas / DOM 渲染**：单元格上万时默认用 `render-mode=\"canvas\"`，滚动更顺；如果需要浏览器自带的 `Ctrl+F` 或读屏软件逐格朗读，切到 `render-mode=\"dom\"`，选区和滚动位置都会留着。",
              "**PDF 内存控制**：用 `:max-file-size` 限制单文件大小，搭配 `default-page-layout=\"continuous\"`，只会渲染当前看得到的那几页。",
            ],
          },
        ],
      },
      {
        id: "recipe-theme-print-export",
        title: "场景 5：暗色主题、Tailwind 共存和打印导出",
        blocks: [
          {
            type: "p",
            text: "用 `<OfficeThemeProvider>` 包住文档区域，就能只在这一块里启用暗色模式、中文界面和紧凑排版，不会影响你外层页面的 Tailwind CSS 或其他组件库。打印直接调 `window.print()` 就行。",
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
  // 内置 @media print 会自动隐藏工具栏/侧栏并按纸张尺寸分页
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
      <button @click="printDocument">打印</button>
      <button @click="uploadExportedBytes">导出并上传</button>
    </div>
    <DocxEditor :editor="editor" :editable="true" :show-toolbar="true" />
  </OfficeThemeProvider>
</template>`,
          },
        ],
      },
      {
        id: "recipe-cross-frame-agent",
        title: "场景 6：跨 iframe、多标签页和外部 Agent 连接",
        blocks: [
          {
            type: "p",
            text: "`@arcships/office-agent` 内置了几种现成的连接方式，可以把当前页面里的文档会话安全地开放给父页面 iframe、同源的其他标签页、远端 WebSocket 服务或者浏览器的 WebMCP。",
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

// 1. 跨 iframe（显式 origin 白名单 + authToken）
const iframeHandle = attachWindowMessageBridge(bridge, {
  allowedOrigins: ["https://workspace.example.com"],
  authToken: "session-token",
})

// 2. 同源多标签页协同
const tabHandle = attachBroadcastChannelBridge(bridge, {
  channelName: "office-tabs-sync",
})

// 3. 通过 WebSocket 连接远端 Agent 或桌面程序
const wsConn = connectWebSocketBridge(bridge, {
  url: "wss://agent.example.com/office-rpc",
  mode: "mcp",
  reconnect: true,
})

// 4. 注册为浏览器原生 WebMCP 工具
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
            text: "想看具体的工具参数定义和多模型适配写法，可以继续看 [Agent 工具 Schema](/#/docs/agent-tool-schema) 和 [Agent 与交互 API](/#/docs/api-agent-interaction)。",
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
    title: "整体架构",
    enTitle: "Architecture",
    description:
      "人和 AI 怎么配合改文档、12 个包怎么分层、怎么对接你自己的业务，以及统一的界面规范。",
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
        title: "人和 AI 怎么配合",
        blocks: [
          {
            type: "p",
            text: "Agentic Office UI 让**人**和 **AI Agent** 直接操作浏览器里的同一份文档。选区定位、查看修改对比、确认接受和导出文件，全程都在前端完成。",
          },
          {
            type: "ol",
            items: [
              "**选中引用（人 → AI）**：你在查看器或纯文档画布里选中文字、表格单元格、幻灯片对象或框选区域，组件会生成一个带格式校验的 `OfficeReferenceConfirmEvent`。",
              "**执行修改（AI → 文档会话）**：`@arcships/office-agent` 收到大模型工具调用或 MCP 请求后，先校验权限和版本号（防止并发覆盖），再在内存里的文档副本上做修改。",
              "**审阅改动**：在 `review` 模式下，修改会直接画成修订标记（比如 DOCX 的 `w:ins`/`w:del`）、高亮框或对比卡片，你可以逐条接受、拒绝，或者全部撤销。",
              "**原样导出**：确认保存后，DOCX 和 PPTX 只改编辑过的部分，原文件其余内容原样保留；PDF 和 OFD 走增量保存，尽量不动原有的结构和签章。",
            ],
          },
        ],
      },
      {
        id: "four-layers",
        title: "12 个包怎么分层",
        blocks: [
          {
            type: "p",
            text: "12 个 npm 包按依赖关系分成四层，方便按需安装，也方便在不依赖 Vue 的环境里单独使用：",
          },
          {
            type: "table",
            headers: ["分层", "包含的包", "负责什么"],
            rows: [
              ["L0 交互规范", "`@arcships/office-interaction`", "零依赖纯 TS：跨格式引用格式、`OfficeEditableSession`、参数校验和共享多语言文案"],
              ["L1 核心解析与编辑", "`@arcships/docx-core` `@arcships/xlsx-core` `@arcships/pptx-core` `@arcships/ofd-core`", "不依赖 Vue：文档模型、WASM/Worker 运行实例、文件读写，以及 `./agent` 和 `./editor` 子入口"],
              ["L2 Agent 运行时", "`@arcships/office-agent`", "不依赖 Vue：内存会话管理、JSON-RPC / MCP 工具接口、多模型格式转换和多种浏览器连接方式"],
              ["L3 Vue 界面组件", "`@arcships/vue-ui` `@arcships/vue-docx` `@arcships/vue-xlsx` `@arcships/vue-pptx` `@arcships/vue-pdf` `@arcships/vue-ofd`", "Vue 3 的完整查看器/编辑器、纯文档画布、共用工具栏和通用业务组件"],
            ],
          },
          {
            type: "callout",
            variant: "info",
            title: "不依赖 Vue 的纯逻辑入口",
            text: "在 Node.js、Web Worker 或后台脚本里，可以直接导入 `@arcships/docx-core/agent`、`@arcships/xlsx-core/agent`、`@arcships/pptx-core/editor`、`@arcships/ofd-core/agent` 和 `@arcships/vue-pdf/headless`，不会把 Vue 界面代码打进去。",
          },
        ],
      },
      {
        id: "extension-points",
        title: "怎么对接你自己的业务",
        blocks: [
          {
            type: "p",
            text: "库本身只专注做好文档显示、编辑和交互协议，下面这些常见业务环节都留好了接口，方便接进你现有的系统：",
          },
          {
            type: "table",
            headers: ["业务场景", "常用接口 / 回调", "怎么接"],
            rows: [
              ["**AI 对话与提示词**", "`@reference-confirm`、`toOpenAITools` / `toAnthropicTools` / `toGeminiTools`", "监听用户选区事件放到你的聊天框里，把生成的工具定义传给大模型 SDK，再把模型调用转发给会话"],
              ["**云存储和上传保存**", "`toBytes()`、`getDocxBytes()`、`saveBytesToLocal()`", "本地下载直接调 `saveBytesToLocal()`；要传 S3、OSS 或自家后端，直接拿导出的 `Uint8Array` / `ArrayBuffer`"],
              ["**OCR 与识别框叠加**", "`PdfVisualObjectProvider`、`DocxBlockHighlights`、`BoundingBoxCitations`", "把后端 OCR 或版面分析返回的坐标转成标准格式，直接画到文档页面上"],
              ["**国密 CA 电子签章验签**", "`verifyOfdSeals(doc, verifier)`、`:verify-seal-signature`", "把 `sealBytes`、`signedValueBytes` 和 `signatureXmlBytes` 传给你自己的国密验签服务，返回验签结果"],
            ],
          },
        ],
      },
      {
        id: "design-system-v2",
        title: "统一的界面风格和图标",
        blocks: [
          {
            type: "p",
            text: "五种格式共用同一套 Design System v2 样式，放进同一个工作台里看起来是一整套产品：",
          },
          {
            type: "ul",
            items: [
              "**细边框（0.5px）与中性配色**：工具栏、侧栏和属性面板统一用中性色和 `0.5px` 细线，视觉重心留给文档正文。",
              "**五种格式代表色**：只在图标、选中状态等小面积位置区分格式——DOCX 蓝、XLSX 绿、PPTX 橙、PDF 红、OFD 印章红。",
              "**共用的工具栏和面板**：`OfficeRibbon`、`OfficeNavPane`、`OfficeInspectorPane` 和 `OfficeSelectionOverlay` 统一了布局和快捷键体验。",
              "**统一图标组件**：界面里都用 `@arcships/vue-ui` 导出的 `<OfficeIcon name=\"...\" />`，也支持通过 `provideOfficeIcons` 换成你自己的图标。",
            ],
          },
          {
            type: "p",
            text: "去 [主题与图标定制](/#/docs/theming-icons) 可以查看完整的颜色变量和自定义图标写法。",
          },
          {
            type: "demo-card",
            title: "查看共用工具栏和组件演示",
            desc: "看看 Design System v2 的基础组件、工具栏、导航侧栏和属性面板。",
            to: "/chrome",
            accent: "neutral",
            cta: "打开 Chrome 演示",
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
    title: "DOCX 文档",
    enTitle: "DOCX Guide",
    description:
      "DOCX 和 ODT 只读预览、流畅的富文本编辑、修订批注协作，以及导出保留原格式。",
    accent: "docx",
    packages: ["@arcships/vue-docx", "@arcships/docx-core"],
    demoRoute: "/docx-editor",
    sections: [
      {
        id: "scenarios",
        title: "常见用法",
        blocks: [
          {
            type: "ul",
            items: [
              "**合同审阅与修订协作**：多人或人机协作留痕修改，右侧批注支持回复和标记已解决，也能一键接受或拒绝修订。",
              "**模板批量填充**：用 `@arcships/docx-core/agent` 或表单字段弹窗（`DocxFormFieldDialog`）按结构替换内容，保留原有排版。",
              "**ODT 在线预览**：直接打开 `.odt` / `.ott` / `.odm` / `.fodt` 文件，自动进入只读分页浏览模式。",
            ],
          },
        ],
      },
      {
        id: "components",
        title: "三个主要组件",
        blocks: [
          {
            type: "table",
            headers: ["组件", "定位", "适合什么场景"],
            rows: [
              ["`DocxViewer`", "完整只读查看器", "带工具栏、缩略图侧栏、搜索、布局切换（`continuous`/`single`/`spread`）、修订/批注显示和打印"],
              ["`DocxEditor`", "完整编辑器", "内置格式工具栏、顶部水平刻度尺 `DocxHorizontalRuler`、表格操作、查找替换、批注作者和右键菜单"],
              ["`DocxDocumentSurface`", "纯文档画布", "没有工具栏和外框，只画分页纸面和批注栏，适合自己写外壳或接 `@reference-confirm` 引用"],
            ],
          },
          {
            type: "demo-card",
            title: "DOCX 编辑器在线演示",
            desc: "试试 Mirror 输入、顶部水平刻度尺、跨段选区、右键菜单以及修订和批注。",
            to: "/docx-editor",
            accent: "docx",
            badge: "可编辑",
            cta: "打开 DOCX 编辑器",
          },
        ],
      },
      {
        id: "use-docx-editor",
        title: "从外部控制编辑器：useDocxEditor",
        blocks: [
          {
            type: "p",
            text: "用 `useDocxEditor()` 可以把保存、撤销/重做、修订显示和页面设置按钮放到组件外面。编辑区采用 Mirror 模式：没在改的段落保持静态精准排版，当前正在打字的段落由 `<textarea>` 接管，中文输入法（IME）更稳，表格也支持多格框选和直接改字。",
          },
          {
            type: "code",
            lang: "vue",
            title: "受控 DocxEditor 示例",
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
  console.log("准备上传字节数:", bytes.byteLength)
}

async function jumpToClause(bookmarkName: string) {
  await editorRef.value?.revealBookmark(bookmarkName)
}
</script>

<template>
  <button @click="editor.undo()">撤销</button>
  <button @click="editor.redo()">重做</button>
  <button @click="jumpToClause('clause-liability')">跳转责任条款</button>
  <button @click="handleSave">获取字节</button>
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
              "**`showRuler`**：显示或隐藏顶部的水平刻度尺，拖动页边距和缩进就能实时重排。",
              "**`viewMode`**：在 `DocxDocumentSurface` / `DocxViewer` 上切换 `continuous`（连续滚动）、`single`（单页）和 `spread`（双页并排）。",
              "**`revealBookmark(name)`**：通过组件 ref 直接滚动并高亮对应的书签位置。",
            ],
          },
        ],
      },
      {
        id: "revisions-comments",
        title: "修订显示和批注回复",
        blocks: [
          {
            type: "p",
            text: "`revisionDisplay` 决定修订怎么在页面上显示，不管选哪个，底层数据里的修订记录都不会丢：",
          },
          {
            type: "ul",
            items: [
              "**`balloons`（默认）**：删掉的内容移到右侧空白处用卡片显示，正文读起来更干净。",
              "**`inline`**：新增（绿色下划线）和删除（红色删除线）直接标在正文里，适合窄屏阅读。",
              "**`none`**：只显示全部接受修订后的最终文本，但仍保留批注卡片。",
            ],
          },
          {
            type: "p",
            text: "批注支持完整的增删改和回复（`addComment` / `replyToComment` / `resolveComment` / `deleteComment`），每一步都能单独撤销，导出时会自动写回 `word/comments.xml`、`word/commentsExtended.xml` 和关系表。",
          },
        ],
      },
      {
        id: "runtime-and-export",
        title: "createDocxRuntime 和原样导出",
        blocks: [
          {
            type: "p",
            text: "不带界面的场景下，用 `@arcships/docx-core/runtime` 的 `createDocxRuntime` 单独起一个 Worker 实例。可以用 `limits` 设置文件大小等上限，用完在 `finally` 里调 `runtime.dispose()`。",
          },
          {
            type: "code",
            lang: "ts",
            title: "独立 Runtime 解析与导出",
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
            text: "AI 改稿场景还可以用 `@arcships/docx-core/agent` 里的 `exportDocxBytePreserving`：只改编辑过的部分，原文件其余 XML 内容原样保留。更多接口见 [组件 API 参考](/#/docs/api-components) 和 [Composables 与 Runtime](/#/docs/api-composables-runtime)。",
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
    title: "XLSX 电子表格",
    enTitle: "XLSX Guide",
    description:
      "内置 WASM 公式引擎，支持电子表格查看、编辑、图表筛选、大表流畅滚动和按需扩展。",
    accent: "xlsx",
    packages: ["@arcships/vue-xlsx", "@arcships/xlsx-core"],
    demoRoute: "/xlsx-editor",
    sections: [
      {
        id: "scenarios",
        title: "常见用法",
        blocks: [
          {
            type: "ul",
            items: [
              "**财务报表试算**：500+ Excel 公式实时重算，编辑公式时会彩色高亮引用的单元格，支持名称框跳转和条件格式。",
              "**在线表格编辑**：增删行列、筛选排序、插入和编辑图表、设置打印页面并导出回原文件。",
              "**大表流畅查看**：放到后台 Worker 里解析，配合 `deferLoadingAboveBytes` 延迟加载，用 Canvas 画表格滚动不卡顿。",
            ],
          },
        ],
      },
      {
        id: "components-and-controller",
        title: "XlsxViewer 与 XlsxSheetSurface",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-xlsx` 支持 `.xlsx`、`.xls`、`.xlsb`、`.xlsm`、`.xltx`、`.xltm` 和 `.csv`。用 `useXlsxViewerController()` 统一管理工作簿数据、选区、编辑命令和撤销历史，再传给 `XlsxViewer`（完整组件）或 `XlsxSheetSurface`（纯表格画布）。",
          },
          {
            type: "callout",
            variant: "tip",
            accent: "xlsx",
            title: "同一个组件支持查看和编辑",
            text: "`<XlsxViewer>` 默认是只读查看模式；加上 `chrome-variant=\"editor\"` 和 `:read-only=\"false\"`，就会切换成带完整工具栏和公式栏的编辑器。",
          },
          {
            type: "code",
            lang: "vue",
            title: "XlsxViewer 编辑模式示例",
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
    @tab-change="(tab) => console.log('切换到:', tab.name)"
  />
</template>`,
          },
          {
            type: "demo-card",
            title: "XLSX 编辑器在线演示",
            desc: "试试公式栏、行列增删、筛选排序、图表编辑、透视表预览和右侧属性面板。",
            to: "/xlsx-editor",
            accent: "xlsx",
            badge: "可编辑",
            cta: "打开 XLSX 编辑器",
          },
        ],
      },
      {
        id: "editing-features",
        title: "Canvas / DOM 双模式和常用功能",
        blocks: [
          {
            type: "ul",
            items: [
              "**Canvas 和 DOM 自由切换**：默认 `render-mode=\"canvas\"`，大表滚动更快；切到 `render-mode=\"dom\"` 会输出真正的 `role=\"gridcell\"` 节点，方便浏览器自带查找和读屏软件使用，切换时不会丢选区和滚动位置。",
              "**自动筛选与排序**：提供 `controller.applyAutoFilterValues()`、`controller.clearAutoFilter()` 和 `controller.sortAutoFilter()`，导出时会自动写回工作表的 `<autoFilter>`。",
              "**图表和数据区域高亮**：支持经典 `<c:style>` 配色、双轴组合图、叠加形状和图片填充；点中图表时会自动框出它引用的数据区域。",
              "**透视表和切片器**：支持预览透视表缓存结果（`controller.pivotTables`）和切片器卡片，导出时原定义完整保留。",
              "**页面设置与打印**：通过 `XlsxPageSetupDialog` 或 `controller.setPageSetup()` 改纸张方向、缩放、边距、网格线和打印区域，整次修改只算一条撤销记录。",
            ],
          },
        ],
      },
      {
        id: "optional-subpaths",
        title: "按需引入：/chart、/map、/webgl",
        blocks: [
          {
            type: "p",
            text: "体积较大的图表几何计算、地图和 WebGL 渲染单独拆成了子路径，用到时再引入，不拖累首屏加载：",
          },
          {
            type: "code",
            lang: "ts",
            title: "按需导入可选扩展",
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
        title: "Worker 隔离和保留 .xlsm 宏文件",
        blocks: [
          {
            type: "p",
            text: "用 `createXlsxRuntime` 可以创建独立的 Worker 并绑定内置的 `bundledXlsxWasmUrl`。打开带宏的 `.xlsm` 工作簿时，导出会默认原样保留 `xl/vbaProject.bin`、`customXml/**`、宏的 `Content-Type` 和 `codeName` 属性。如果想查看或清理宏脚本，可以配合 `@arcships/office-agent` 的 `listScripts`、`readScript`、`stripScripts` 工具。",
          },
          {
            type: "code",
            lang: "ts",
            title: "createXlsxRuntime 隔离示例",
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
            text: "完整接口见 [组件 API 参考](/#/docs/api-components) 和 [Composables 与 Runtime](/#/docs/api-composables-runtime)。",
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
    title: "PPTX 演示文稿",
    enTitle: "PPTX Guide",
    description:
      "支持幻灯片浏览、全屏放映、演讲者备注、自定义播放器以及在线编辑导出。",
    accent: "pptx",
    packages: ["@arcships/vue-pptx", "@arcships/pptx-core"],
    demoRoute: "/pptx-editor",
    sections: [
      {
        id: "scenarios",
        title: "常见用法",
        blocks: [
          {
            type: "ul",
            items: [
              "**在线课件和路演放映**：底部只有一条简洁的控制栏，全屏时只把干净的幻灯片画面投出去。",
              "**演讲者备注**：在 `mode=\"present\"` 下加上 `:show-notes=\"true\"`，就能同时看到当前页备注、下一页缩略图（自动跳过隐藏页）和计时器。",
              "**自定义播放器**：用 `PptxStage` 搭配 `usePptxDocument`、`usePptxPlayback`，把播放画面嵌进你自己设计的界面里。",
              "**在线编辑和导出**：用 `PptxEditor` 改文字和形状，拖动时有对齐辅助线，操作记录支持撤销重做并保留未改部分导出。",
            ],
          },
        ],
      },
      {
        id: "modes-and-components",
        title: "三个主要组件",
        blocks: [
          {
            type: "table",
            headers: ["组件 / 入口", "用途", "主要特点"],
            rows: [
              ["`PptxViewer`", "浏览与放映查看器", "可在 `mode=\"browse\"`（纵向滚动 / 网格视图）和 `mode=\"present\"`（单页放映）间切换"],
              ["`PptxEditor`", "在线编辑器", "基于 `@arcships/pptx-core/editor` 和可撤销操作日志 `PptxOpLog`，随时切到放映模式预览"],
              ["`PptxStage`", "纯幻灯片画布", "没有工具栏和外框，搭配 `usePptxDocument` 和 `usePptxPlayback` 自由定制播放器"],
            ],
          },
          {
            type: "demo-card",
            title: "PPTX 编辑器在线演示",
            desc: "试试幻灯片编辑、对齐辅助线、只改编辑过的部分导出，以及全屏放映控制条。",
            to: "/pptx-editor",
            accent: "pptx",
            badge: "可编辑",
            cta: "打开 PPTX 编辑器",
          },
        ],
      },
      {
        id: "present-and-media",
        title: "全屏放映、外部媒体限制和转场支持说明",
        blocks: [
          {
            type: "ul",
            items: [
              "**只投影观众画面**：调用组件 ref 的 `enterFullscreen()` 时，全屏里只有幻灯片本身，工具栏、缩略图和备注都留在你自己的页面里。",
              "**缩略图网格视图**：`viewMode=\"sorter\"` 会按可视区域按需渲染网格，电脑和手机上都能顺畅浏览很多页。",
              "**控制外部音视频来源**：设置 `externalMedia=\"allowed\"` 并配合 `externalMediaUrlPolicy` 白名单，决定允许加载哪些外部媒体地址。",
              "**转场支持清单**：`capabilityReport` 会逐页告诉你哪些转场（如 `cut`/`fade`/`push`/`cover`/`uncover`/`wipe`/`split`）完整支持，遇到复杂 3D 切换时方便你在页面上给用户提示。",
            ],
          },
        ],
      },
      {
        id: "minimal-composition",
        title: "搭一个自定义播放器：PptxStage + usePptxDocument + usePptxPlayback",
        blocks: [
          {
            type: "p",
            text: "把这两个组合式函数绑到 `<PptxStage>` 上，播放条、进度和快捷键就都能按你自己的想法来写：",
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
      <button @click="playback.previous()">上一步</button>
      <button @click="playback.next()">下一步</button>
      <button @click="playback.goToSlide(0)">回到首页</button>
      <button @click="playback.pause()">暂停</button>
      <button @click="playback.resume()">继续</button>
    </div>
  </div>
</template>`,
          },
          {
            type: "callout",
            variant: "tip",
            accent: "pptx",
            title: "跳页请统一调用 playback.goToSlide()",
            text: "在 `renderMode: \"slide\"` 放映模式下，用 `playback.goToSlide(index)` 跳页能保证当前页码和动画步骤不会错位。",
          },
          {
            type: "p",
            text: "完整接口见 [组件 API 参考](/#/docs/api-components) 和 [Composables 与 Runtime](/#/docs/api-composables-runtime)。",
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
    title: "PDF 文档",
    enTitle: "PDF Guide",
    description:
      "基于 PDFium WASM 的高清渲染、按字符精确选字、批注涂黑脱敏、表单填写、加密解锁和后台批处理。",
    accent: "pdf",
    packages: ["@arcships/vue-pdf"],
    demoRoute: "/pdf-editor",
    sections: [
      {
        id: "scenarios",
        title: "常见用法",
        blocks: [
          {
            type: "ul",
            items: [
              "**合同高亮和批注**：支持高亮、下划线、文本框、形状/印章和手绘墨迹，与右侧批注列表联动。",
              "**真正的敏感信息脱敏**：框选脱敏区域并应用后，会从底层彻底删掉对应内容，不只是盖一层黑框。",
              "**AcroForm 在线填表**：支持文本框、复选框、单选按钮和下拉框填写，并能保存回 PDF。",
              "**密码解锁与 iWork 预览**：通过 `:on-password` 弹窗输入密码打开加密文件，也能提取 `.pages` / `.numbers` / `.key` 里自带的预览 PDF。",
            ],
          },
        ],
      },
      {
        id: "components",
        title: "查看、编辑、纯画布和后台入口",
        blocks: [
          {
            type: "table",
            headers: ["组件 / 子入口", "用途", "主要能力"],
            rows: [
              ["`PdfViewer`", "完整只读查看器", "工具栏、`single`/`continuous`/`spread` 布局、缩略图/书签目录、搜索、旋转、下载、打印和密码回调"],
              ["`PdfEditor`", "交互式编辑器", "高亮、文本框、形状/印章、脱敏涂黑与应用、表单填写、安全信息面板、全屏和增量保存"],
              ["`PdfSurface`", "纯文档画布", "默认没有外框（传 `:show-toolbar=\"true\"` 可打开），自带书签目录和缩略图栏"],
              ["`@arcships/vue-pdf/headless`", "不依赖 Vue 的纯逻辑入口", "`createHeadlessPdfAgentSession`、`PDF_AGENT_TOOLS`、`bundledPdfiumWasmUrl`"],
            ],
          },
          {
            type: "demo-card",
            title: "PDF 编辑器在线演示",
            desc: "试试高亮和文本框批注、涂黑脱敏、搜索跳转、安全信息弹窗、全屏和增量保存。",
            to: "/pdf-editor",
            accent: "pdf",
            badge: "PDFium WASM",
            cta: "打开 PDF 编辑器",
          },
        ],
      },
      {
        id: "viewer-setup",
        title: "PdfViewer 接入：密码回调、URL 限制和 50 MiB 上限",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-pdf` 内置了 `pdfium.wasm`（也可以用 `pdfiumWasmUrl` 换成你自己托管的地址）。在高清页面图像上面叠了一层透明文字层，既能按字符精确拖选复制，也照顾到读屏软件和中文缺字回退。默认最大文件限制 `DEFAULT_PDF_MAX_FILE_SIZE` 是 **50 MiB**，可以用 `:max-file-size` 自己调。",
          },
          {
            type: "code",
            lang: "vue",
            title: "PdfViewer 完整接入示例",
            code: `<script setup lang="ts">
import { PdfViewer, type PdfLoadError } from "@arcships/vue-pdf"
import "@arcships/vue-pdf/style.css"

function handleError(err: PdfLoadError) {
  if (err.code === "PDF_TOO_LARGE") {
    console.warn(\`文件超过配额: \${err.actual} > \${err.allowed}\`)
  } else if (err.code === "ENCRYPTED") {
    console.warn("请提供文档打开密码")
  } else {
    console.error(err.code, err.message)
  }
}

async function promptPassword() {
  return window.prompt("请输入 PDF 打开密码") ?? undefined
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
        title: "增量保存和后台脚本批处理",
        blocks: [
          {
            type: "p",
            text: "保存支持 `incremental`（增量追加，保留原来的历史引用）和 `rewrite`（重写整个文件）两种方式。如果是没有界面的后台批量任务（比如提取文字、加高亮或生成副本），直接引入 `@arcships/vue-pdf/headless` 就行：",
          },
          {
            type: "code",
            lang: "ts",
            title: "不带界面的 PDF 批处理",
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
  console.log("总页数:", session.document.pageCount)
  const exported = await session.toBytes({ mode: "incremental" })
  console.log("输出字节:", exported.byteLength)
} finally {
  await session.dispose()
}`,
          },
          {
            type: "p",
            text: "完整接口见 [组件 API 参考](/#/docs/api-components) 和 [Composables 与 Runtime](/#/docs/api-composables-runtime)。",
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
    title: "OFD 版式文档",
    enTitle: "OFD Guide",
    description:
      "支持国标 GB/T 33190-2016 和 GB/T 38540-2020 版式解析、电子签章验签接口、保签保存和导出 PDF。",
    accent: "ofd",
    badge: "GB/T 33190",
    packages: ["@arcships/vue-ofd", "@arcships/ofd-core"],
    demoRoute: "/ofd-editor",
    sections: [
      {
        id: "scenarios",
        title: "常见用法",
        blocks: [
          {
            type: "ul",
            items: [
              "**电子发票解析**：直接读取 `CustomTags` 语义标引、目录大纲和附件，方便接进财务报销流程。",
              "**红头公文显示和批注**：准确还原模板页、CTM 变换、裁剪区域（Clip）、`CGTransform` 字符映射和印章图像。",
              "**对接企业国密 CA 验签**：用 `verifyOfdSeals(doc, verifier)` 把签章里的 ASN.1 字节交给你们现有的 CA 验签服务。",
              "**纯前端转 PDF**：直接在浏览器里调 `exportOfdAsPdf()` 生成标准 PDF 1.4，需要时可以传中文字体文件进去。",
            ],
          },
        ],
      },
      {
        id: "components",
        title: "主要组件和纯逻辑入口",
        blocks: [
          {
            type: "table",
            headers: ["入口", "用途", "说明"],
            rows: [
              ["`OfdViewer`", "OFD 只读查看器", "缩放、翻页、搜索、大纲和 `CustomTags` 标引、附件与签章面板、导出 PDF"],
              ["`OfdEditor`", "OFD 在线编辑器", "直接改文字、加批注、盖章（Stamp）和签章（Sign）弹窗、撤销重做"],
              ["`OfdPageCanvas`", "单页画布", "支持模板页、CTM 变换、Clip、`CGTransform` 和签章图片渲染"],
              ["`@arcships/ofd-core/agent`", "不依赖 Vue 的会话入口", "`createOfdAgentSession`、`openOfdAgentSession`、`OFD_AGENT_TOOLS`"],
            ],
          },
          {
            type: "demo-card",
            title: "OFD 编辑器在线演示",
            desc: "试试电子发票/公文预览、查看签章信息、盖章与签章弹窗以及一键导出 PDF。",
            to: "/ofd-editor",
            accent: "ofd",
            badge: "国标实现",
            cta: "打开 OFD 编辑器",
          },
        ],
      },
      {
        id: "seal-verification",
        title: "对接国密 CA 验签：verifyOfdSeals",
        blocks: [
          {
            type: "p",
            text: "`parseOfdBytes()` 默认只解析 ASN.1 DER `SESeal` 结构信息（签章人、印章名、有效期、摘要和印章图像），属于 `structural-only` 状态。要真正验证签名有效性，调用 `verifyOfdSeals(doc, verifier)`，或者给 `<OfdViewer>` / `<OfdEditor>` 传 `:verify-seal-signature`，把字节发给你们自己的 CA 服务：",
          },
          {
            type: "code",
            lang: "ts",
            title: "接入自己的 CA 验签服务",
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
        title: "不破坏原有签章的增量保存和导出 PDF",
        blocks: [
          {
            type: "p",
            text: "用 `incremental` 增量保存能保护已有电子签章对应内容的哈希不被破坏；调 `exportOfdAsPdf(doc, { cjkFontBytes })` 可以直接在前端导出标准 PDF，传入 TrueType 中文字体后中文排版在不同设备上都一致。",
          },
          {
            type: "code",
            lang: "ts",
            title: "编辑、增量保存与导出 PDF",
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
  remark: "请复核开票金额",
})

// 增量保存，保护既有签章完整性
const savedOfd = exportOfdBytes(model.document, { mode: "incremental" })

// 导出标准 PDF（可传入你自己的 TTF 中文字体文件）
const pdfBytes = exportOfdAsPdf(doc, {
  cjkFontBytes: optionalTtfBytes,
})

console.log(savedOfd.byteLength, pdfBytes.byteLength)`,
          },
          {
            type: "p",
            text: "完整接口见 [组件 API 参考](/#/docs/api-components) 和 [Composables 与 Runtime](/#/docs/api-composables-runtime)。",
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
    title: "支持的文件格式",
    enTitle: "Format Support",
    description:
      "支持哪些文件格式、改错后缀怎么识别，以及遇到加密或损坏文件时怎么提示用户。",
    accent: "neutral",
    badge: "50+ 格式",
    sections: [
      {
        id: "magic-first",
        title: "按文件内容自动识别格式",
        blocks: [
          {
            type: "p",
            text: "很多时候用户传上来的文件后缀名并不靠谱——比如把 .docx 改名成 .wps，或者干脆没写后缀。打开文件时，组件会直接读取文件开头的内容来判断真实类型，而不是只看扩展名。",
          },
          {
            type: "ol",
            items: [
              "**第 1 步 — 检查 ZIP 包内容（文件头 `50 4B 03 04`）**：看里面有没有 `[Content_Types].xml`（OOXML）、`OFD.xml`（国标 OFD）、`mimetype`（ODF）或 `QuickLook/Preview.pdf`（Apple iWork）。",
              "**第 2 步 — 检查 PDF 文件头（`%PDF-`）**：直接交给 PDF 查看器或后台会话打开。",
              "**第 3 步 — 检查老版 Office 复合文档（文件头 `D0 CF 11 E0 A1 B1 1A E1`）**：看内部目录区分 Word（`.doc`/`.wps`/`.wpt`）、Excel（`.xls`/`.et`/`.ett`）、PPT（`.ppt`/`.dps`/`.dpt`），顺便检查有没有加密或权限锁。",
              "**第 4 步 — 检查文本、XML 或网页头**：识别云文档指针 JSON、`{\\rtf`、`MIME-Version` MHTML、Office 2003 XML、`.fodt`、HTML `<table>` 以及 CSV/TSV。",
              "**第 5 步 — 按后缀名和 MIME 兜底**：前面几步都判断不出来时，再用文件名后缀推断。",
            ],
          },
        ],
      },
      {
        id: "supported-matrix",
        title: "支持哪些格式（50+ 后缀名）",
        blocks: [
          {
            type: "table",
            headers: ["归类引擎", "支持的后缀 / 文件类型", "支持程度"],
            rows: [
              ["DOCX", "`.docx` `.docm` `.dotx` `.dotm`", "完整查看、编辑、修订批注；导出时只改编辑过的部分，原文件其余内容原样保留"],
              ["DOCX（兼容阅读）", "`.odt` `.ott` `.odm` `.otm` `.oth` `.fodt` `.doc` `.dot` `.wps` `.wpt` `.rtf` `.mht` `.mhtml` `word-xml-2003`", "按文件内容自动识别；ODF 文档内置只读打开，传统格式支持识别并接入转换流程"],
              ["XLSX", "`.xlsx` `.xlsm` `.xlsb` `.xltx` `.xltm` `.xls` `.csv`", "完整查看、编辑、WASM 公式和图表；`.xlsm` 默认原样保留 VBA 宏"],
              ["XLSX（兼容）", "`.xlt` `.et` `.ett` `.ods` `.ots` `.tsv` `.tab` `html-xls` `excel-xml-2003`", "按文件内容自动识别；`CsvViewer` 支持大体积 CSV/TSV 快速只读预览"],
              ["PPTX", "`.pptx` `.pptm` `.ppsx` `.ppsm` `.potx` `.potm`", "完整浏览、放映、演讲者备注、编辑，导出时原样保留未改部分"],
              ["PPTX（兼容）", "`.ppt` `.pps` `.pot` `.dps` `.dpt` `.odp` `.otp`", "按文件内容自动识别并统一分流"],
              ["PDF", "`.pdf`", "PDFium WASM 渲染、按字符精确选字、批注、涂黑脱敏，支持增量保存和重写保存"],
              ["PDF（iWork 预览）", "`.pages` `.numbers` `.key`", "提取文件里自带的 `QuickLook/Preview.pdf` 来预览"],
              ["OFD", "`.ofd`", "国标 GB/T 33190 解析、显示、在线编辑、不破坏签章的增量保存、导 PDF 和验签接口"],
            ],
          },
        ],
      },
      {
        id: "error-codes",
        title: "遇到打不开的文件怎么处理",
        blocks: [
          {
            type: "p",
            text: "如果文件加密、损坏、带权限限制或者只是个云端快捷方式，识别器会返回一个带明确 `code` 的 `OfficeLoadError`，方便你在页面里给用户准确的提示：",
          },
          {
            type: "table",
            headers: ["错误码", "什么时候出现", "建议怎么提示用户"],
            rows: [
              ["`WPS_CLOUD_POINTER`", "`.kdoc`/`.ksheet`/`.kslide` 或包含 `kso_cloud_doc` 的云文档占位文件", "告诉用户这不是完整文件，请先在 WPS 里另存为本地文件后再上传"],
              ["`PASSWORD_REQUIRED`", "老版 Office 或 OOXML 里检测到 `EncryptedPackage` / `EncryptionInfo` 加密数据", "弹出密码框让用户输入密码，或者提示先解密再传"],
              ["`UNSUPPORTED_DRM`", "检测到厂商的 DRM / 权限保护信息", "提示文件有权限保护无法直接打开，请先申请无限制版本或导出通用格式"],
              ["`CORRUPT_CFB`", "老版 Office 复合文档内部结构损坏", "提示文件可能没传完整或已损坏，请重新下载/上传源文件"],
              ["`IWORK_PREVIEW_PDF_MISSING`", "Apple iWork 的 `.pages`/`.numbers`/`.key` 里没有 `QuickLook/Preview.pdf`", "提示用户在 Pages/Numbers/Keynote 里保存时勾选包含预览，或直接导出成 PDF"],
            ],
          },
        ],
      },
    ],
  },
]
