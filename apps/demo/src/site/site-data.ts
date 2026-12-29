import type { FormatAccent } from "./docs/types"

export interface FormatSpec {
  id: Exclude<FormatAccent, "neutral">
  ext: string
  label: string
  color: string
  titleZh: string
  titleEn: string
  subtitleZh: string
  subtitleEn: string
  keyApi: string
  packages: string[]
  demoRoute: string
  docSlug: string
  capabilitiesZh: string[]
  capabilitiesEn: string[]
  code: string
  codeTitle: string
}

export interface QuickStartTab {
  id: FormatAccent
  label: string
  ext: string
  color: string
  title: string
  lang: string
  packages: string[]
  demoRoute: string
  demoLabelZh: string
  demoLabelEn: string
  docSlug: string
  summaryZh: string
  summaryEn: string
  code: string
}

export interface PackageMeta {
  name: string
  version: string
  layer: "core" | "vue" | "agent"
  accent: FormatAccent
  descZh: string
  descEn: string
  docSlug: string
  npmUrl: string
}

export type DemoCategory =
  | "Agent"
  | "DOCX"
  | "XLSX"
  | "PPTX"
  | "PDF"
  | "OFD"
  | "UI Blocks"
  | "Runtime"

export type ShowcaseCategory = "Agent" | "Office" | "Blocks"

export const SHOWCASE_CATEGORIES: ShowcaseCategory[] = ["Agent", "Office", "Blocks"]

export interface DemoItem {
  path: string
  title: string
  category: DemoCategory
  showcaseCategory?: ShowcaseCategory
  accent: FormatAccent
  icon?: string
  pkg?: string
  descZh: string
  descEn: string
  badge?: string
}

export const SITE_VERSION = "v1.0.0-rc.1"
export const REPO_URL = "https://github.com/arcships/agentic-office-ui"
export const RELEASES_URL = "https://github.com/arcships/agentic-office-ui/releases"

export const FORMAT_SPECS: FormatSpec[] = [
  {
    id: "docx",
    ext: ".DOCX",
    label: "Word / DOCX",
    color: "var(--fmt-docx)",
    titleZh: "Word 文档",
    titleEn: "Word Document Engine",
    subtitleZh: "还原 Word 分页、修订批注和分栏页眉，也支持打开 ODT/FODT。",
    subtitleEn: "Pixel-accurate pagination, tracked changes, columns, and ODT/FODT support.",
    keyApi: "<DocxEditor /> · useDocxEditor()",
    packages: ["@arcships/vue-docx", "@arcships/docx-core"],
    demoRoute: "/docx-editor",
    docSlug: "docx",
    capabilitiesZh: ["连续 / 单页 / 双页显示", "修订留痕与批注回复", "表格拖拽与图片环绕", "改动外的内容原样保留"],
    capabilitiesEn: ["Continuous / single / spread", "Tracked changes & threads", "Tables & wrapped images", "Byte-preserving export"],
    codeTitle: "DocxDemo.vue",
    code: `<script setup lang="ts">
import { DocxEditor, useDocxEditor } from "@arcships/vue-docx"
import "@arcships/vue-docx/style.css"

const editor = useDocxEditor()

async function saveDocument() {
  const bytes = await editor.getDocxBytes()
  console.log("DOCX bytes:", bytes.byteLength)
}
</script>

<template>
  <button @click="saveDocument">保存字节</button>
  <DocxEditor
    :editor="editor"
    :editable="true"
    :show-toolbar="true"
    :show-comment-tools="true"
  />
</template>`,
  },
  {
    id: "xlsx",
    ext: ".XLSX",
    label: "Excel / XLSX",
    color: "var(--fmt-xlsx)",
    titleZh: "电子表格与公式",
    titleEn: "Spreadsheet & Formula Engine",
    subtitleZh: "内置 WASM 公式计算和图表渲染，后台线程隔离，CSV/TSV 也能秒开。",
    subtitleEn: "WASM formula evaluation, charts, Worker isolation, and fast CSV/TSV viewer.",
    keyApi: "<XlsxViewer /> · useXlsxViewerController()",
    packages: ["@arcships/vue-xlsx", "@arcships/xlsx-core"],
    demoRoute: "/xlsx-editor",
    docSlug: "xlsx",
    capabilitiesZh: ["500+ Excel 公式实时重算", "内嵌图表与条件格式", "后台线程超时自动恢复", "精准引用单元格和区域"],
    capabilitiesEn: ["500+ live Excel formulas", "Charts & conditional styles", "Worker timeout & recovery", "Cell & range references"],
    codeTitle: "XlsxDemo.vue",
    code: `<script setup lang="ts">
import {
  XlsxViewer,
  useXlsxAgentSession,
  useXlsxViewerController,
} from "@arcships/vue-xlsx"
import "@arcships/vue-xlsx/style.css"

const props = defineProps<{ workbook: ArrayBuffer }>()
const controller = useXlsxViewerController({
  file: props.workbook,
  fileName: "budget.xlsx",
})
const session = useXlsxAgentSession(controller)

async function runFormulaPatch() {
  await session.applyAgentTransaction({
    calls: [{ tool: "write_cells", args: { cells: [{ cell: "D4", formula: "=SUM(B4:C4)" }] } }],
  })
}
</script>

<template>
  <button @click="runFormulaPatch">写入公式</button>
  <XlsxViewer
    :controller="controller"
    chrome-variant="editor"
    :read-only="false"
    height="720px"
  />
</template>`,
  },
  {
    id: "pptx",
    ext: ".PPTX",
    label: "PowerPoint / PPTX",
    color: "var(--fmt-pptx)",
    titleZh: "演示文稿",
    titleEn: "Presentation & Stage Engine",
    subtitleZh: "支持浏览和全屏放映，带转场动画、演讲者备注和形状编辑。",
    subtitleEn: "Browse & Present modes, transitions timeline, speaker notes, and shape editing.",
    keyApi: "<PptxStage /> · usePptxPlayback()",
    packages: ["@arcships/vue-pptx", "@arcships/pptx-core"],
    demoRoute: "/pptx-editor",
    docSlug: "pptx",
    capabilitiesZh: ["浏览 / 放映双模式", "Morph 与常见转场动画", "可自定义播放界面", "图表、形状与音视频"],
    capabilitiesEn: ["Browse & Present modes", "Morph & slide transitions", "Composable headless stage", "SmartArt, charts & media"],
    codeTitle: "PptxDemo.vue",
    code: `<script setup lang="ts">
import { ref, shallowRef } from "vue"
import {
  PptxStage,
  usePptxDocument,
  usePptxPlayback,
  type PptxStageExpose,
} from "@arcships/vue-pptx"
import "@arcships/vue-pptx/style.css"

const deckBytes = shallowRef<ArrayBuffer | null>(null)
const stageRef = ref<PptxStageExpose | null>(null)
const doc = usePptxDocument(() => stageRef.value?.element ?? null, {
  source: () => deckBytes.value,
  session: { renderMode: "slide" },
})
const playback = usePptxPlayback(doc)
</script>

<template>
  <button @click="playback.previous()">上一页</button>
  <button @click="playback.next()">下一页</button>
  <PptxStage ref="stageRef" style="height: 540px" />
</template>`,
  },
  {
    id: "pdf",
    ext: ".PDF",
    label: "PDF / PDFium",
    color: "var(--fmt-pdf)",
    titleZh: "PDF 预览与批注",
    titleEn: "PDFium Render & Annotate",
    subtitleZh: "纯前端 PDFium 渲染，按字符精确选字，支持高亮、涂黑脱敏和本地保存。",
    subtitleEn: "Browser WASM rasterization, char-level selection, highlights, redaction, and save.",
    keyApi: "<PdfEditor /> · <PdfSurface />",
    packages: ["@arcships/vue-pdf"],
    demoRoute: "/pdf-editor",
    docSlug: "pdf",
    capabilitiesZh: ["按字符精确选字引用", "高亮、文本框与涂黑脱敏", "目录大纲与缩略图栏", "无需后端直接保存 PDF"],
    capabilitiesEn: ["Char-geometry references", "Highlight, text & redaction", "Outlines & thumbnails", "Zero-backend local save"],
    codeTitle: "PdfDemo.vue",
    code: `<script setup lang="ts">
import { ref } from "vue"
import { PdfSurface } from "@arcships/vue-pdf"
import "@arcships/vue-pdf/style.css"

const totalPages = ref(0)
const surfaceRef = ref()
</script>

<template>
  <PdfSurface
    ref="surfaceRef"
    :source="{ kind: 'url', url: '/samples/sample.pdf' }"
    :show-toolbar="true"
    :show-thumbnails="true"
    @document-load-success="totalPages = $event"
  />
</template>`,
  },
  {
    id: "ofd",
    ext: ".OFD",
    label: "OFD 国标版式",
    color: "var(--fmt-ofd)",
    titleZh: "OFD 国标版式与签章",
    titleEn: "OFD & Electronic Seals",
    subtitleZh: "纯浏览器解析 GB/T 33190-2016 和 GB/T 38540-2020，支持验签、编辑和转 PDF。",
    subtitleEn: "Pure-browser GB/T 33190-2016 & GB/T 38540-2020 seal verification, edit, and PDF export.",
    keyApi: "<OfdEditor /> · exportOfdAsPdf()",
    packages: ["@arcships/vue-ofd", "@arcships/ofd-core"],
    demoRoute: "/ofd-editor",
    docSlug: "ofd",
    capabilitiesZh: ["按国标原生解析渲染", "电子签章核验与标引读取", "增量保存不破坏原有签章", "一键导出为标准 PDF"],
    capabilitiesEn: ["Native GB/T 33190 rendering", "Seal verify & custom tags", "Incremental seal-safe save", "One-click PDF export"],
    codeTitle: "OfdDemo.vue",
    code: `<script setup lang="ts">
import { shallowRef } from "vue"
import { OfdEditor, exportOfdAsPdf, parseOfdBytes } from "@arcships/vue-ofd"
import "@arcships/vue-ofd/style.css"

const ofdBytes = shallowRef<Uint8Array | null>(null)

function downloadPdf() {
  if (!ofdBytes.value) return
  const pdf = exportOfdAsPdf(parseOfdBytes(ofdBytes.value))
  console.log("Exported PDF bytes:", pdf.byteLength)
}
</script>

<template>
  <button @click="downloadPdf">导出 PDF</button>
  <OfdEditor :source="ofdBytes" file-name="invoice.ofd" locale="zh-CN" />
</template>`,
  },
]

export const QUICKSTART_TABS: QuickStartTab[] = [
  ...FORMAT_SPECS.map((fmt) => ({
    id: fmt.id as FormatAccent,
    label: fmt.id.toUpperCase(),
    ext: fmt.ext,
    color: fmt.color,
    title: fmt.codeTitle,
    lang: "vue",
    packages: fmt.packages,
    demoRoute: fmt.demoRoute,
    demoLabelZh: `打开 ${fmt.id.toUpperCase()} 在线演示`,
    demoLabelEn: `Open ${fmt.id.toUpperCase()} Live Demo`,
    docSlug: fmt.docSlug,
    summaryZh: fmt.subtitleZh,
    summaryEn: fmt.subtitleEn,
    code: fmt.code,
  })),
  {
    id: "neutral",
    label: "Agent / MCP",
    ext: "RPC",
    color: "var(--site-text)",
    title: "office-agent.ts",
    lang: "ts",
    packages: ["@arcships/office-agent"],
    demoRoute: "/agent-workspace",
    demoLabelZh: "体验 Agent Workspace",
    demoLabelEn: "Launch Agent Workspace",
    docSlug: "office-agent",
    summaryZh: "一套运行时统一管理 5 种文档，改稿先看预览，通过 6 种方式接入任意 AI 或 MCP 客户端。",
    summaryEn: "Connect all 5 formats to any LLM or MCP client via one runtime, proposal diffs, and 6 transports.",
    code: `import {
  createOfficeAgentRuntime,
  createOfficeAgentBridge,
  extractSessionContent,
} from "@arcships/office-agent"
import { createMcpHandler, registerWebMcpTools } from "@arcships/office-agent/transports"

const runtime = createOfficeAgentRuntime()
const session = await runtime.open(fileBytes, { fileName: "report.docx" })
const content = await extractSessionContent(session)
const bridge = createOfficeAgentBridge(runtime)

// Expose over MCP JSON-RPC or WebMCP in the browser
const mcp = createMcpHandler(bridge)
const webMcp = registerWebMcpTools(bridge)
console.log(content.format, Boolean(mcp && webMcp))`,
  },
]

export const PUBLIC_PACKAGES: PackageMeta[] = [
  {
    name: "@arcships/office-agent",
    version: "1.0.0-rc.1",
    layer: "agent",
    accent: "neutral",
    descZh: "纯前端不依赖界面的 Agent 运行时，内置 MCP 接口、批量操作和 6 种接入方式",
    descEn: "Browser-native headless Agent runtime, MCP JSON-RPC bridge, batch DSL, and 6 transports",
    docSlug: "office-agent",
    npmUrl: "https://www.npmjs.com/package/@arcships/office-agent",
  },
  {
    name: "@arcships/office-interaction",
    version: "1.0.0-rc.1",
    layer: "agent",
    accent: "neutral",
    descZh: "不绑定框架的对象引用规范、选区事件、数据校验与坐标模型",
    descEn: "Framework-neutral object reference contract, selection events, validation, and geometry",
    docSlug: "reference-selection",
    npmUrl: "https://www.npmjs.com/package/@arcships/office-interaction",
  },
  {
    name: "@arcships/vue-ui",
    version: "1.0.0-rc.1",
    layer: "vue",
    accent: "neutral",
    descZh: "Reka UI 基础组件、图标、区域标注、文件浏览器和 Schema 编辑器",
    descEn: "Reka UI primitives, OfficeIcon, region annotator, file system, and schema builder",
    docSlug: "vue-ui",
    npmUrl: "https://www.npmjs.com/package/@arcships/vue-ui",
  },
  {
    name: "@arcships/vue-docx",
    version: "1.0.0-rc.1",
    layer: "vue",
    accent: "docx",
    descZh: "Vue 3 DOCX 预览器、纯文档画布和完整编辑器",
    descEn: "Vue 3 DOCX viewer, minimal document surface, and full rich-text editor",
    docSlug: "docx",
    npmUrl: "https://www.npmjs.com/package/@arcships/vue-docx",
  },
  {
    name: "@arcships/docx-core",
    version: "1.0.0-rc.1",
    layer: "core",
    accent: "docx",
    descZh: "DOCX 文档模型、排版引擎、编辑命令、ODT 读取与后台运行实例",
    descEn: "DOCX document model, layout engine, edit commands, ODT reader, and Worker/WASM runtime",
    docSlug: "docx",
    npmUrl: "https://www.npmjs.com/package/@arcships/docx-core",
  },
  {
    name: "@arcships/vue-xlsx",
    version: "1.0.0-rc.1",
    layer: "vue",
    accent: "xlsx",
    descZh: "Vue 3 XLSX 预览与编辑器，支持图表、地图、公式栏和 Agent 会话",
    descEn: "Vue 3 XLSX viewer and editor with charts, maps, formula bar, and Agent sessions",
    docSlug: "xlsx",
    npmUrl: "https://www.npmjs.com/package/@arcships/vue-xlsx",
  },
  {
    name: "@arcships/xlsx-core",
    version: "1.0.0-rc.1",
    layer: "core",
    accent: "xlsx",
    descZh: "XLSX 工作簿模型、WASM 公式引擎、图表处理与后台线程恢复",
    descEn: "XLSX workbook model, WASM formula engine, charts, and Worker lifecycle runtime",
    docSlug: "xlsx",
    npmUrl: "https://www.npmjs.com/package/@arcships/xlsx-core",
  },
  {
    name: "@arcships/vue-pptx",
    version: "1.0.0-rc.1",
    layer: "vue",
    accent: "pptx",
    descZh: "Vue 3 PPTX 浏览与放映组件、缩略图以及不带界面的组合式 API",
    descEn: "Vue 3 PPTX viewer, editor, presenter stage, thumbnails, and headless composables",
    docSlug: "pptx",
    npmUrl: "https://www.npmjs.com/package/@arcships/vue-pptx",
  },
  {
    name: "@arcships/pptx-core",
    version: "1.0.0-rc.1",
    layer: "core",
    accent: "pptx",
    descZh: "PPTX 演示模型、浏览器会话、转场动画时间轴与播放控制",
    descEn: "PPTX presentation model, browser document sessions, transitions, and playback controller",
    docSlug: "pptx",
    npmUrl: "https://www.npmjs.com/package/@arcships/pptx-core",
  },
  {
    name: "@arcships/vue-pdf",
    version: "1.0.0-rc.1",
    layer: "vue",
    accent: "pdf",
    descZh: "基于 PDFium WASM 的 Vue 3 PDF 预览器、纯文档画布与批注编辑器",
    descEn: "PDFium WASM-powered Vue 3 PDF viewer, minimal surface, and annotation editor",
    docSlug: "pdf",
    npmUrl: "https://www.npmjs.com/package/@arcships/vue-pdf",
  },
  {
    name: "@arcships/vue-ofd",
    version: "1.0.0-rc.1",
    layer: "vue",
    accent: "ofd",
    descZh: "纯浏览器 Vue 3 OFD 预览与编辑器，支持电子签章核验与 Agent 会话",
    descEn: "Pure-browser Vue 3 OFD viewer and editor with seal verification and Agent sessions",
    docSlug: "ofd",
    npmUrl: "https://www.npmjs.com/package/@arcships/vue-ofd",
  },
  {
    name: "@arcships/ofd-core",
    version: "1.0.0-rc.1",
    layer: "core",
    accent: "ofd",
    descZh: "GB/T 33190-2016 解析、GB/T 38540-2020 验签、增量保存与转 PDF",
    descEn: "GB/T 33190-2016 parser, GB/T 38540-2020 seal verifier, incremental saver & PDF export",
    docSlug: "ofd",
    npmUrl: "https://www.npmjs.com/package/@arcships/ofd-core",
  },
]

export const DEMO_CATEGORIES: DemoCategory[] = [
  "Agent",
  "DOCX",
  "XLSX",
  "PPTX",
  "PDF",
  "OFD",
  "UI Blocks",
  "Runtime",
]

export const SHOWCASE_DEMOS: DemoItem[] = [
  {
    path: "/agent-workspace",
    title: "Agent Workspace",
    category: "Agent",
    showcaseCategory: "Agent",
    accent: "neutral",
    icon: "bot",
    pkg: "@arcships/office-agent",
    badge: "Flagship",
    descZh: "五种文档协作、选区引用与改动审阅",
    descEn: "Unified 5-format Agent citations & proposal diffs.",
  },
  {
    path: "/docx-editor",
    title: "DOCX Editor",
    category: "DOCX",
    showcaseCategory: "Office",
    accent: "docx",
    icon: "file-text",
    pkg: "@arcships/vue-docx",
    badge: "Editor",
    descZh: "分页排版、修订批注与富文本编辑",
    descEn: "Paginated layout, revisions & rich-text editing.",
  },
  {
    path: "/xlsx-editor",
    title: "XLSX Editor",
    category: "XLSX",
    showcaseCategory: "Office",
    accent: "xlsx",
    icon: "file-spreadsheet",
    pkg: "@arcships/vue-xlsx",
    badge: "Editor",
    descZh: "内置 500+ 公式、图表与条件格式",
    descEn: "WASM 500+ formulas, charts & conditional styles.",
  },
  {
    path: "/pptx-editor",
    title: "PPTX Editor",
    category: "PPTX",
    showcaseCategory: "Office",
    accent: "pptx",
    icon: "presentation",
    pkg: "@arcships/vue-pptx",
    badge: "Editor",
    descZh: "幻灯片编辑、转场动画与全屏放映",
    descEn: "Slide editing, transitions & fullscreen stage.",
  },
  {
    path: "/pdf-editor",
    title: "PDF Editor",
    category: "PDF",
    showcaseCategory: "Office",
    accent: "pdf",
    icon: "file-pdf",
    pkg: "@arcships/vue-pdf",
    badge: "Editor",
    descZh: "PDF 渲染、高亮批注与脱敏保存",
    descEn: "PDFium render, highlights & redaction save.",
  },
  {
    path: "/ofd-editor",
    title: "OFD Editor",
    category: "OFD",
    showcaseCategory: "Office",
    accent: "ofd",
    icon: "stamp",
    pkg: "@arcships/vue-ofd",
    badge: "Editor",
    descZh: "国标版式、电子签章核验与导出 PDF",
    descEn: "GB/T 33190 layout, seals & PDF export.",
  },
  {
    path: "/csv-viewer?demo=1",
    title: "CSV Viewer",
    category: "UI Blocks",
    showcaseCategory: "Blocks",
    accent: "xlsx",
    icon: "table",
    pkg: "@arcships/vue-ui",
    badge: "Block",
    descZh: "大体积 CSV/TSV 快速预览与检索",
    descEn: "Fast RFC 4180 / UTF-16 tabular viewer.",
  },
  {
    path: "/file-system?demo=1",
    title: "File System",
    category: "UI Blocks",
    showcaseCategory: "Blocks",
    accent: "neutral",
    icon: "folder-open",
    pkg: "@arcships/vue-ui",
    badge: "Block",
    descZh: "四种视图浏览文件并直接预览文档",
    descEn: "Four-view browser with built-in previews.",
  },
  {
    path: "/schema-builder?demo=1",
    title: "Schema Builder",
    category: "UI Blocks",
    showcaseCategory: "Blocks",
    accent: "neutral",
    icon: "braces",
    pkg: "@arcships/vue-ui",
    badge: "Block",
    descZh: "JSON Schema 可视化编辑与校验",
    descEn: "Visual JSON Schema builder & live validation.",
  },
]

export const INTERNAL_VERIFICATION_DEMOS: DemoItem[] = [
  // Agent (1)
  {
    path: "/ui-refine-compare",
    title: "UI Refine 对比",
    category: "Agent",
    accent: "neutral",
    badge: "Compare",
    descZh: "对比各格式和样式优化前后的界面效果。",
    descEn: "Before/after split stage across all formats and tokens.",
  },

  // DOCX (3)
  {
    path: "/docx-viewer",
    title: "DOCX Viewer",
    category: "DOCX",
    accent: "docx",
    badge: "Viewer",
    descZh: "预览 DOCX 和 ODT/FODT，支持分页、搜索和修订气球。",
    descEn: "Preview DOCX and ODT/FODT with pagination and search.",
  },
  {
    path: "/docx-surface",
    title: "DOCX Surface",
    category: "DOCX",
    accent: "docx",
    badge: "Surface",
    descZh: "只留分页画布，工具栏放在外层页面里，支持引用确认。",
    descEn: "Minimal paged surface with host controls and references.",
  },
  {
    path: "/docx-parity",
    title: "DOCX Parity",
    category: "DOCX",
    accent: "docx",
    badge: "Verify",
    descZh: "用同一份文档对比预览器和只读编辑器的显示是否一致。",
    descEn: "Side-by-side parity check for DocxViewer and DocxEditor.",
  },

  // XLSX (2)
  {
    path: "/xlsx-viewer",
    title: "XLSX Viewer",
    category: "XLSX",
    accent: "xlsx",
    badge: "Viewer",
    descZh: "浏览多张工作表，支持公式栏、查找、图表和样式渲染。",
    descEn: "Workbook viewer with formulas, search, and charts.",
  },
  {
    path: "/xlsx-surface",
    title: "XLSX Surface",
    category: "XLSX",
    accent: "xlsx",
    badge: "Surface",
    descZh: "只留表格网格，支持选中单元格、行列、图表和区域。",
    descEn: "Minimal sheet grid for cells, ranges, and chart refs.",
  },

  // PPTX (3)
  {
    path: "/pptx-viewer",
    title: "PPTX Viewer",
    category: "PPTX",
    accent: "pptx",
    badge: "Viewer",
    descZh: "支持浏览和全屏放映，带转场动画、备注和搜索。",
    descEn: "Browse/present PPTX with transitions and speaker notes.",
  },
  {
    path: "/pptx-surface",
    title: "PPTX Surface",
    category: "PPTX",
    accent: "pptx",
    badge: "Surface",
    descZh: "单页或纵向幻灯片画布，支持选中文字、形状和区域。",
    descEn: "Slide stage for selecting text, shapes, or regions.",
  },
  {
    path: "/pptx-headless",
    title: "PPTX 最小组合",
    category: "PPTX",
    accent: "pptx",
    badge: "Headless",
    descZh: "只用文档、播放和画布三个接口搭出自定义播放器。",
    descEn: "Minimal custom deck built with three public APIs.",
  },

  // PDF (2)
  {
    path: "/pdf-viewer",
    title: "PDF Viewer",
    category: "PDF",
    accent: "pdf",
    badge: "Viewer",
    descZh: "清晰的 PDF 阅读器，带缩放、搜索、目录和缩略图。",
    descEn: "PDF viewer with zoom, search, outlines, and thumbs.",
  },
  {
    path: "/pdf-surface",
    title: "PDF Surface",
    category: "PDF",
    accent: "pdf",
    badge: "Surface",
    descZh: "连续滚动的 PDF 页面，按字符精确选字或框选区域。",
    descEn: "Continuous PDF pages with char-level text selection.",
  },

  // OFD (1)
  {
    path: "/ofd-viewer",
    title: "OFD Viewer",
    category: "OFD",
    accent: "ofd",
    badge: "Viewer",
    descZh: "预览 GB/T 33190 版式，支持签章核验和导出 PDF。",
    descEn: "View OFD files, verify seals, and export to PDF.",
  },

  // UI Blocks (4)
  {
    path: "/components",
    title: "Components",
    category: "UI Blocks",
    accent: "neutral",
    badge: "Blocks",
    descZh: "签名板、上传、标注框、布局和文档拆分组件。",
    descEn: "Signature pad, upload, bounding boxes, and splits.",
  },
  {
    path: "/file-components",
    title: "File components",
    category: "UI Blocks",
    accent: "neutral",
    badge: "Blocks",
    descZh: "展示 FileUpload 和 FileThumbnail 的各种交互状态。",
    descEn: "State matrix for FileUpload and FileThumbnail blocks.",
  },
  {
    path: "/primitives",
    title: "Primitives",
    category: "UI Blocks",
    accent: "neutral",
    badge: "Reka UI",
    descZh: "基于 Reka UI 的菜单、弹窗、抽屉和提示等基础组件。",
    descEn: "Reka-based menus, dialogs, sheets, tabs, and toasts.",
  },
  {
    path: "/chrome",
    title: "Chrome",
    category: "UI Blocks",
    accent: "neutral",
    badge: "Chrome",
    descZh: "各格式共用的工具栏、侧栏、查找条和状态栏。",
    descEn: "Shared viewer toolbars, sidebars, and status chrome.",
  },

  // Runtime (3)
  {
    path: "/runtime-limits",
    title: "Runtime Limits",
    category: "Runtime",
    accent: "neutral",
    badge: "Guard",
    descZh: "设置 DOCX/XLSX 的大小与内存上限，查看报错格式。",
    descEn: "Configure resource limits and inspect error payloads.",
  },
  {
    path: "/runtime-worker",
    title: "Worker Lifecycle",
    category: "Runtime",
    accent: "xlsx",
    badge: "Worker",
    descZh: "测试 XLSX 后台线程超时、取消、终止和自动恢复。",
    descEn: "Verify XLSX Worker timeout, cancel, and recovery.",
  },
  {
    path: "/runtime-isolation",
    title: "Runtime Isolation",
    category: "Runtime",
    accent: "docx",
    badge: "WASM",
    descZh: "验证多个 DOCX 实例之间的 WASM 和限额互相独立。",
    descEn: "Verify isolated DOCX Runtime instances and limits.",
  },
]

export const ALL_DEMOS: DemoItem[] = [...SHOWCASE_DEMOS, ...INTERNAL_VERIFICATION_DEMOS]

export const NAV_DEMO_GROUPS: Array<{
  category: ShowcaseCategory
  accent: FormatAccent
  labelZh: string
  labelEn: string
}> = [
  { category: "Agent", accent: "neutral", labelZh: "Agent 协同", labelEn: "Agent" },
  { category: "Office", accent: "neutral", labelZh: "Office 五格式", labelEn: "Office Formats" },
  { category: "Blocks", accent: "neutral", labelZh: "常用业务组件", labelEn: "UI Blocks" },
]
