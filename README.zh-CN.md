<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/hex-prism-app-icon-dark.svg">
  <img src="docs/assets/brand/hex-prism-app-icon-light.svg" alt="Agentic Office UI — Hex Prism 标志" width="80" height="80">
</picture>

# Agentic Office UI

**面向 Office Agent 人机协作的 Vue 3 组件库。**

让人看得清文档、指得准对象，也把 Agent 真正能定位到的引用交给它。

[English](README.md) · 简体中文

[![Docs & Demo](https://img.shields.io/badge/Docs%20%26%20Demo-pages.dev-09090b?logo=cloudflarepages&logoColor=F38020)](https://agentic-office-ui.pages.dev)
[![npm rc](https://img.shields.io/npm/v/@arcships/vue-docx/rc?label=npm%20rc&color=2563eb)](https://www.npmjs.com/org/arcships)
[![npm stable](https://img.shields.io/npm/v/@arcships/vue-docx?label=npm%20stable&color=cb3837)](https://www.npmjs.com/org/arcships)
[![CI](https://img.shields.io/github/actions/workflow/status/arcships/agentic-office-ui/ci.yml?branch=master&event=push&label=CI)](https://github.com/arcships/agentic-office-ui/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/actions/workflow/status/arcships/agentic-office-ui/release.yml?event=push&label=Release)](https://github.com/arcships/agentic-office-ui/actions/workflows/release.yml)
[![Vue](https://img.shields.io/badge/Vue-%3E%3D3.2.25%20%3C4-42b883)](https://vuejs.org/)
[![License](https://img.shields.io/badge/license-Apache--2.0-blue)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/arcships/agentic-office-ui?style=flat)](https://github.com/arcships/agentic-office-ui/stargazers)

[在线演示与文档](https://agentic-office-ui.pages.dev) · [开始使用](docs/guide/getting-started.md) · [引用选择](docs/guide/reference-selection.md) · [Agent 工具与 MCP](docs/api/office-agent-tool-schema.md) · [评测基准](benchmarks/README.zh-CN.md) · [组件手册](docs/components/README.md) · [完整文档](docs/INDEX.md)

<br/>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/readme-hero-zh-dark.png">
  <img src="docs/assets/brand/readme-hero-zh-light.png" alt="Agentic Office UI：一套纯浏览器引擎，驾驭五种办公格式，为 AI Agent 而生" width="100%">
</picture>

</div>

> **v1.0.0-rc.1 候选版本（`@rc`）：** 12 个公开包统一版本号——浏览器原生查看与编辑 **Word、Excel、PPT、PDF、OFD** 五种格式，按文件内容自动识别 51 种格式，配备 Design System v2 与 Kubai Icons，以及可选的 `@arcships/office-agent` 多模态 MCP 运行时。（稳定版 `@latest` 仍为 `0.11.0`。）

## 真实界面预览

<table>
  <tr>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/agent-workspace.png" alt="Agent 工作区：固定段落引用与待审阅修改提案对比" width="100%">
      <br/><sub><strong>Agent 工作区</strong> — 固定引用目标与 Proposal Diff 逐项审阅（接受 / 拒绝）</sub>
    </td>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/docx-editor.png" alt="Word DOCX 编辑器：Kubai 图标工具栏、标尺、大纲侧栏与分页合同" width="100%">
      <br/><sub><strong>Word / DOCX 编辑器</strong> — 确定性分页、标尺、行内修订与属性检查器</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/xlsx-editor.png" alt="Excel XLSX 编辑器：公式、条件格式、柱状图与嵌入图片" width="100%">
      <br/><sub><strong>Excel / XLSX 编辑器</strong> — 实时 WASM 公式、数据条、图表与嵌入图片</sub>
    </td>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/pptx-editor.png" alt="PPT PPTX 编辑器：缩略图、对齐辅助线、演讲者备注与属性检查器" width="100%">
      <br/><sub><strong>PPT / PPTX 编辑器</strong> — 幻灯片画布、吸附辅助线、备注区与时间轴播放</sub>
    </td>
  </tr>
</table>

<details>
<summary><strong>展开更多截图：PDF 编辑器与 OFD 编辑器</strong></summary>

<table>
  <tr>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/pdf-editor.png" alt="PDF 编辑器：AcroForm 表单字段、批注与增量保存状态" width="100%">
      <br/><sub><strong>PDF 编辑器</strong> — PDFium WASM 渲染、AcroForm 表单、批注与永久脱敏</sub>
    </td>
    <td width="50%" align="center" valign="top">
      <img src="docs/assets/showcase/ofd-editor.png" alt="OFD 编辑器：GB/T 33190-2016 版式页面、验签侧栏与合规信息面板" width="100%">
      <br/><sub><strong>OFD 编辑器</strong> — GB/T 33190-2016 版式编辑、电子签章校验与导出 PDF</sub>
    </td>
  </tr>
</table>

</details>

## 为什么需要这个库

Agent 改 Office 文件时通常直接读写代码，但人看到的却是段落、单元格、图表、幻灯片上的图形和某块页面区域。这往往会带来两个麻烦：Agent 在后台改文件时，人看不到文档现状，很难核对改了哪里；“第二页右下角那张表”人一眼就懂，但 Agent 很难稳定定位。

Agentic Office UI 用一套结构化、可重新定位的引用把人与 Agent 接起来：

```mermaid
flowchart LR
  A["预览 Office 文件"] --> B["选中文字、单元格、对象或区域"]
  B --> C["生成精确引用"]
  C --> D["你的应用把指令和引用发给 Agent"]
  D --> E["审阅修改建议，或重新加载结果并回到原位置"]
  E --> B
```

- **五种格式的浏览器组件**：Word、Excel、PPT、PDF、OFD 的查看器、编辑器和纯文档画布，全部在浏览器本地完成。
- **精确且可重新定位的引用**：带上文档版本号、语义定位、内容片段、统一坐标和可靠度，不用把原始 DOM 塞进提示词。
- **可选的多模态 Agent 运行时**：`@arcships/office-agent` 把 91 个分格式工具、修改建议审阅、PNG 截图、双坐标和 MCP 串成一套。
- **隔离的样式与纯逻辑核心**：样式限定在 `[data-office-theme]` / `[data-office-app]` 下，内置 0.5px 细线风格和 Kubai Icons；共享类型和纯函数放在 `@arcships/office-interaction`。

## 支持的格式

五种核心格式共用统一的 **51 种格式自动识别逻辑**（优先读取文件内容判断真实格式），覆盖现代 OOXML（15 种）、WPS 和传统 OLE2/CFBF（`.wps`、`.et`、`.dps`、`.doc`、`.xls`、`.ppt`）、文本与表格（`.csv`、`.tsv`、`.rtf`、HTML/MHTML/XML）、开放文档（`.odt` 只读、`.ods`、`.odp`）、国标 GB/T 33190-2016 OFD，以及 Apple iWork（`.pages`、`.numbers`、`.key` 内嵌预览提取）。

| 格式 | 生态 | 主要能力 | 引用目标 |
|---|---|---|---|
| **Word** | Office · WPS · ODT | 查看、编辑、分页显示、搜索、缩略图、批注、行内与气球修订、表单域、导入导出 | 精确文字、页面、页面区域 |
| **Excel** | Office · WPS · CSV | 工作表、实时 WASM 公式、WPS `DISPIMG` 图片、图表（含 chartEx）、透视表/切片器、条件格式、数据验证、冻结窗格、撤销重做 | 工作表、单元格、范围、行、列、图表、区域 |
| **PPT** | Office · WPS · ODP | 连续预览、缩略图、搜索、对象事件、时间轴动画、`morph`/切换、音视频、激光笔/画笔演讲者视图、全屏与编辑 | 幻灯片、图形内文字、可见对象、组合层级、区域 |
| **PDF** | 阅读 · 批注 · 编辑 | PDFium WASM 渲染、翻页、缩放、旋转、缩略图、搜索、文字选择、中文缺字修复、AcroForm 表单填写、批注、永久脱敏、增量保存、下载 | 按字符精确范围、页面、页面区域 |
| **OFD** | 国标版式 · 签章 | GB/T 33190-2016 解析渲染、GB/T 38540-2020 电子签章结构校验、`CGTransform` 字符映射、大纲、自定义 XML 标引、增量保存（不破坏已有签章）、导出 PDF | 大纲、标引、页面与批注 |

## 快速开始

按需安装用到的包：

```bash
pnpm add @arcships/vue-docx @arcships/docx-core
pnpm add @arcships/vue-xlsx @arcships/xlsx-core
pnpm add @arcships/vue-pptx @arcships/pptx-core
pnpm add @arcships/vue-pdf
pnpm add @arcships/vue-ofd @arcships/ofd-core
pnpm add @arcships/office-agent
```

**1. 直接挂载查看器或编辑器**（并引入对应样式）：

```vue
<script setup lang="ts">
import { PptxViewer } from "@arcships/vue-pptx"
import "@arcships/vue-pptx/style.css"

defineProps<{ file: File | null }>()
</script>

<template>
  <PptxViewer :source="file" mode="browse" height="720px" />
</template>
```

其他格式的开箱组件分别是 `DocxViewer`、`DocxEditor`、`XlsxViewer`、`PdfViewer`、`OfdViewer` 和 `CsvViewer`。

**2. 把用户选择变成可定位的引用：**

```vue
<script setup lang="ts">
import { shallowRef } from "vue"
import type { OfficeReferenceConfirmEvent } from "@arcships/office-interaction"
import { XlsxSheetSurface, useXlsxViewerController } from "@arcships/vue-xlsx"

const props = defineProps<{ file: ArrayBuffer }>()
const controller = useXlsxViewerController({ file: props.file, fileName: "budget-2026.xlsx" })
const selectedReference = shallowRef<OfficeReferenceConfirmEvent["reference"]>()

function onReferenceConfirm(event: OfficeReferenceConfirmEvent) {
  selectedReference.value = event.reference
}
</script>

<template>
  <XlsxSheetSurface
    :controller="controller"
    document-id="budget-2026.xlsx"
    selection-mode="content"
    @reference-confirm="onReferenceConfirm"
  />
</template>
```

关于 `content`、`object`、`region` 三种选择模式、事件、实例方法和状态归属，见 [引用选择接入指南](docs/guide/reference-selection.md)。

## Agent 运行时与 MCP

`@arcships/office-agent` 可以在浏览器或 Node.js 中脱离界面独立运行，把任意文档画布接入大模型 Agent：

- **91 个分格式工具** — DOCX（`23`）、XLSX（`21`）、PPTX（`22`）、PDF（`15`）、OFD（`10`），共用统一对象编号（`docx:n3`、`xlsx:Model!B2:B5`、`pptx:s0:el5`、`pdf:p0:annot2`、`ofd:p0:obj3`）。
- **42 个 JSON-RPC 2.0 方法与 27 个内置 MCP 工具** — 支持 MCP（`2025-03-26`）资源、不用 `eval` 的 Batch DSL v2.0，以及 `review` / `immediate` 两种修改模式。
- **多模态截图与双坐标** — `office/capturePreview` 返回 PNG 图片、`px` / `norm` / 原生单位坐标（`emu`、`mm`、`pt`、`twips`）和编号标注（`[#k]`）。
- **6 种浏览器通信方式与模型适配** — 支持 MCP、WebMCP、WebSocket、`postMessage`/`MessagePort`、`BroadcastChannel` 和 GlobalHandle，内置 OpenAI、Anthropic、Gemini 工具适配器。

```ts
import { createOfficeAgentBridge, createOfficeAgentRuntime } from "@arcships/office-agent"
import { createMcpHandler } from "@arcships/office-agent/transports"

const runtime = createOfficeAgentRuntime({ defaultMode: "review" })
const session = await runtime.open(fileBytes, { fileName: "contract.docx" })

const bridge = createOfficeAgentBridge(runtime)
const mcp = createMcpHandler(bridge, { includeBuiltInTools: true })

// 暴露 MCP 资源（office://sessions/{id}/*）以及全部 27 个内置工具和会话工具
const tools = await mcp.listTools()
console.log(session.sessionId, tools.length)
```

完整协议与工具定义见 [Office Agent 工具与协议 Schema（`v1.0.0-rc.1`）](docs/api/office-agent-tool-schema.md)。

## 能力边界

项目按三层拆分，方便你按需引入，并通过明确的接口接入自己的业务系统：

| 层次 | 提供的能力 | 扩展接口 / 限制 |
|---|---|---|
| **核心 Vue 视图层**（`@arcships/vue-*`、`@arcships/*-core`、`@arcships/office-interaction`、`@arcships/vue-ui`） | 五种格式的渲染与编辑、Design System v2 工具栏、Kubai Icons、引用选择、重新定位、结构化错误和随包 Worker/WASM 文件 | `@reference-confirm`、`selection-mode`、`resolve` / `describe`、`captureReferencePreview()`（未挂载截图方法时返回 `CAPTURE_UNSUPPORTED`），PDF 公开体积上限 `50 MiB`（`PDF_TOO_LARGE`） |
| **可选 Agent 运行时**（`@arcships/office-agent`） | 浏览器和 Node 纯逻辑会话、42 个 JSON-RPC 2.0 方法、MCP（`2025-03-26`）与 WebMCP、6 种通信方式、91 个分格式工具、修改建议审阅、`capturePreview` 双坐标与编号标注、不用 `eval` 的 Batch DSL v2.0 | `runtime.attach(session, { capturePreview })`、`policy`（`readOnly`、`deniedTools`、`onBeforeMutate`）、`toOpenAITools` / `toAnthropicTools` / `toGeminiTools`、`sampleMedia` 回调 |
| **你的应用扩展层** | 聊天界面与提示词编排、云端存储与多人协作同步、扫描件 OCR / 视觉理解 / 语音转写（ASR）、CA 证书链密码学验签 | `OfficeReferenceConfirmEvent`、MCP 资源（`office://sessions/{id}/*`）、`openOfficeSession` / `office/exportBytes` + `expectedRevision`（`REVISION_CONFLICT`）、`verify_ofd_seals` |

<details>
<summary><strong>按场景选择接入入口</strong></summary>

| 目标 | 推荐入口 |
|---|---|
| 尽快显示一个文件 | `DocxViewer`、`XlsxViewer`、`PdfViewer`、`PptxViewer`、`OfdViewer`、`CsvViewer` |
| 围绕文档自建工具栏 | `DocxDocumentSurface`、`XlsxSheetSurface`、`PdfSurface`、`PptxStage` |
| 自建 DOCX 编辑器 | `DocxEditor` 或 `useDocxEditor` |
| 自建 PPTX 播放器 | `usePptxDocument` + `usePptxPlayback` + `PptxStage` |
| 运行 Agent 会话与 MCP/RPC | `@arcships/office-agent`（`openOfficeSession`、`createOfficeAgentRuntime`、`createMcpHandler`） |
| 在 Vue 之外处理文档模型 | `@arcships/docx-core`、`@arcships/xlsx-core`、`@arcships/pptx-core`、`@arcships/ofd-core` |
| 使用共享引用类型和纯选择逻辑 | `@arcships/office-interaction` |
| 组合自己的选择界面 | `@arcships/vue-ui` 的 `OfficeObjectOutlineLayer`、`OfficeRegionSelector` |

</details>

<details>
<summary><strong>全部 12 个公开包（<code>v1.0.0-rc.1</code>）与版本线</strong></summary>

| 包 | 用途 |
|---|---|
| [`@arcships/office-interaction`](packages/office-interaction/README.md) | 跨格式引用、运行时校验、候选导航、几何计算和选择状态 |
| [`@arcships/docx-core`](packages/docx-core/README.md) | DOCX 模型、分页布局、编辑命令、引用转换和运行时 |
| [`@arcships/vue-docx`](packages/vue-docx/README.md) | DOCX 画布、查看器、编辑器和组合函数 |
| [`@arcships/xlsx-core`](packages/xlsx-core/README.md) | XLSX 模型、WASM 公式、图表、引用转换和运行时 |
| [`@arcships/vue-xlsx`](packages/vue-xlsx/README.md) | XLSX 画布、查看器和控制器 |
| [`@arcships/vue-pdf`](packages/vue-pdf/README.md) | PDFium 画布、查看器、引用转换和渲染运行时 |
| [`@arcships/pptx-core`](packages/pptx-core/README.md) | PPTX 预览/播放模型、对象编号、引用转换和浏览器控制器 |
| [`@arcships/vue-pptx`](packages/vue-pptx/README.md) | PPTX 画布、查看器、缩略图、交互事件和播放组合函数 |
| [`@arcships/vue-ui`](packages/vue-ui/README.md) | 通用选择基础组件、Kubai 图标，以及上传、签名、缩略图、引用框、版面组件和 CSV 查看器 |
| [`@arcships/ofd-core`](packages/ofd-core/README.md) | GB/T 33190-2016 OFD 与 GB/T 38540-2020 签章解析、编辑模型、增量保存与 PDF 导出 |
| [`@arcships/vue-ofd`](packages/vue-ofd/README.md) | Vue 3 OFD 查看器、编辑器、页面画布与 Agent 会话组合函数 |
| [`@arcships/office-agent`](packages/office-agent/README.md) | 浏览器和 Node 可用的纯逻辑 Office Agent 运行时、JSON-RPC/MCP 桥接、大模型适配与 6 种浏览器通信方式 |

12 个公开包统一在 `1.0.0-rc.1` 候选版本线上（npm dist-tag `rc`，稳定版 `latest` 仍为 `0.11.0`）。PPTX 两个包从 `0.3.0` 开始公开，`0.4.0` 增加了最小组合接口；OFD 两个包从 `0.10.0` 开始加入，`@arcships/office-agent` 从 `0.11.0` 开始加入。

`@arcships/xlsx-core` 已经把 patched `duke-sheets 0.1.24` WASM 打包在一起，业务页面只需装这一个依赖就能运行公式引擎。

</details>

<details>
<summary><strong>常见落地场景与宿主扩展接口</strong></summary>

- **AI 文档审阅助手**：把 `DocxEditor` / `XlsxViewer` 和 `@arcships/office-agent` 的 `review` 模式搭在一起，Agent 先给出修订、单元格修改或批注建议，你在文档里逐条接受或拒绝。
- **多格式文档工作台**：用统一入口在同一套响应式界面（桌面 / 平板 / 手机）里打开 OOXML、WPS（`.wps`/`.et`/`.dps`）、ODF、OLE2、PDF、OFD 和 iWork 文件。
- **自定义界面和播放器**：用 `DocxDocumentSurface`、`XlsxSheetSurface`、`PdfSurface` 或 `usePptxDocument` + `usePptxPlayback` + `PptxStage`，套上你自己的工具栏、批注栏或演讲视图。
- **保留签章的 OFD 与永久脱敏的 PDF**：校验 GB/T 38540-2020 电子签章结构，并以增量方式保存 OFD（不改动已签章页字节）；在 PDF 里完成标记脱敏（`mark_redaction`）到彻底清除内容（`apply_redactions`）的流程。
- **宿主扩展方式**：对话界面监听 `OfficeReferenceConfirmEvent` 并调用 `dispatchLlmToolCall()`；存储通过 `openOfficeSession(bytes)` / `office/exportBytes` 与 `expectedRevision` 防止并发覆盖（`REVISION_CONFLICT`）；OCR、视觉理解和语音转写接入 `office/capturePreview`、`office/extractMedia`、`office/sampleMedia`；CA 验签配合内置 `verify_ofd_seals` 使用。

</details>

## 开源评测基准与标准

- **[`benchmarks/`](benchmarks/README.zh-CN.md)** — 7 个评测赛道和体验评分项，运行 `node benchmarks/run.mjs` 即可复测；总索引见 [`benchmarks/catalog.json`](benchmarks/catalog.json)，机器可读工具 Schema 见 [`benchmarks/schemas/office-agent-tools.schema.json`](benchmarks/schemas/office-agent-tools.schema.json)。
- **[渲染与协作操作规范（`v1.0.0-rc.1`）](docs/standards/rendering-and-operations-standard.md)** — 五种格式的渲染要求、51 种格式识别、Design System v2 与 Kubai Icons 规范、人机双模编辑、保留未编辑字节以及发布检查项。
- **[Office Agent 工具与协议 Schema（`v1.0.0-rc.1`）](docs/api/office-agent-tool-schema.md)** — 直接从构建产物提取的 42 个 JSON-RPC 2.0 方法、27 个内置 MCP `office_*` 工具、91 个分格式工具、Batch DSL v2.0 与 20 个错误码。

## 文档导航

| 使用指南与格式 | 架构、组件与 API |
|---|---|
| [开始使用](docs/guide/getting-started.md) · [引用选择接入指南](docs/guide/reference-selection.md) | [组件手册](docs/components/README.md) · [公开 API 规范](docs/api/public-api-contract.md) |
| [DOCX 指南](docs/guide/docx.md) · [XLSX 指南](docs/guide/xlsx.md) | [对象语义与选择设计](docs/product/object-semantics-and-selection.md) |
| [PDF 指南](docs/guide/pdf.md) · [PPTX 指南](docs/guide/pptx.md) | [技术设计](docs/product/object-reference-and-selection-technical-design.md) · [完整文档索引](docs/INDEX.md) |

<details>
<summary><strong>本地开发与发版质量检查</strong></summary>

当前验证环境基线为 Node.js `22.13.0` 和 pnpm `9.0.6`，浏览器测试还会用到 `requirements-ci.txt` 里的 Python 依赖。

```bash
pnpm install --frozen-lockfile
pnpm dev
pnpm typecheck
pnpm build           # 类型检查 + 构建（带 Turborepo 缓存）
pnpm build:changed   # 仅构建相对 origin/master 有变动的包
pnpm test
pnpm test:release    # 完整发版检查
```

每个候选版本发版前都会按真实包边界跑完类型检查、全工作区构建、单元与组件测试、真实浏览器测试与压力流程、两份隔离源码的可复现构建、12 个 npm 压缩包在工作区外独立安装、Vue 与浏览器兼容性矩阵、文档检查、图标规则和发版就绪检查。详见 [VERIFICATION.md](VERIFICATION.md) 与 [RELEASE_NOTES.md](RELEASE_NOTES.md)。

</details>

## 参与贡献

欢迎提 Issue 和范围清晰的 Pull Request。提交 PR 前请：

1. 说清楚对应的使用场景和涉及的文件格式；
2. 把具体业务状态留在你的应用层，保证核心选择组件足够通用；
3. 在合适的层级补上测试，改了公开 API 时同步验证真实包导入；
4. 运行 `pnpm check`，并更新相关指南或 API 说明。

遇到 Bug、兼容问题或有新想法，请在 [GitHub Issues](https://github.com/arcships/agentic-office-ui/issues) 反馈，复现时尽量附上最小的测试文件。

## 致谢与开源署名

本项目基于 Apache-2.0 协议开源。DOCX 和 XLSX 的视觉与交互基线参考了公开的 Extend UI（`extend-hq/ui`，MIT，固定对比提交 `70fe70c6f1e1eee53954c6923f3d9f583557a57e`），图标通过 Kubai Icons（`kubai-icons-vue`）统一接入。上游来源见 [docs/upstream-extend-ui.md](docs/upstream-extend-ui.md)，完整许可证文本与逐文件归属索引见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) 和 [docs/upstream/extend-ui.md](docs/upstream/extend-ui.md)。

## 许可证

[Apache License 2.0](LICENSE)
