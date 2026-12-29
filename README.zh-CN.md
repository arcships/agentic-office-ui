<div align="center">

<img src="docs/assets/banner-agent-collaboration.png" alt="Agentic Office UI：让人看得见、指得准，让 Agent 找得到" width="100%">

<br/>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/hex-prism-app-icon-dark.svg">
  <img src="docs/assets/brand/hex-prism-app-icon-light.svg" alt="Agentic Office UI — Hex Prism 标志" width="76" height="76">
</picture>

# Agentic Office UI

**面向 Office Agent 人机协作的 Vue 3 组件库。**

让人看得清文档、指得准对象，也把 Agent 真正能定位到的引用交给它。

[English](README.md) · 简体中文

[![npm stable](https://img.shields.io/npm/v/@arcships/vue-docx?label=npm%20stable&color=cb3837)](https://www.npmjs.com/org/arcships)
[![CI](https://github.com/arcships/agentic-office-ui/actions/workflows/ci.yml/badge.svg)](https://github.com/arcships/agentic-office-ui/actions/workflows/ci.yml)
[![Release](https://github.com/arcships/agentic-office-ui/actions/workflows/release.yml/badge.svg)](https://github.com/arcships/agentic-office-ui/actions/workflows/release.yml)
[![Vue](https://img.shields.io/badge/Vue-%3E%3D3.2.25%20%3C4-42b883)](https://vuejs.org/)
[![License](https://img.shields.io/badge/license-Apache--2.0-blue)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/arcships/agentic-office-ui?style=flat)](https://github.com/arcships/agentic-office-ui/stargazers)

[开始使用](docs/guide/getting-started.md) · [引用选择](docs/guide/reference-selection.md) · [评测基准](benchmarks/README.zh-CN.md) · [组件手册](docs/components/README.md) · [API](docs/api/README.md) · [完整文档](docs/INDEX.md)

</div>

Agentic Office UI 是一个开源的 Vue 3 组件库。它让你在浏览器里直接查看和编辑 **DOCX、XLSX、PPTX、PDF 和 OFD**，还能把用户在画面上的选中操作转成结构化、可重新定位的引用。

项目按需拆分了三块：Vue 视图组件负责渲染、编辑工具栏和引用选择；可选的 `@arcships/office-agent` 负责不依赖界面的会话管理、截图、修改建议审阅以及 JSON-RPC/MCP 接入；聊天窗口、大模型调用、账号和云端存储留在你的应用里，按自己喜欢的方式接入。

> **版本状态（`v0.11.0`）：** 12 个公开包统一在 `0.11.0` 版本线上。现在已支持五种核心格式（DOCX、XLSX、PPTX、PDF、OFD）的查看与编辑、按文件内容自动识别 51 种格式、视觉引用选择、Design System v2 和 Kubai Icons 图标，以及可选的 `@arcships/office-agent` 运行时——内置 `office/capturePreview` 截图（带双坐标和编号标注）、修改建议审阅（`review` / `immediate` 两种模式）和 6 种浏览器通信方式。

## 为什么需要这个库

Agent 改 Office 文件时通常直接读写代码，但人看到的却是段落、表格、图表、幻灯片上的图形和某块页面区域。

这就经常遇到两个麻烦：

1. Agent 在后台改文件时，人看不到文档现状，很难核对改了哪里。
2. “第二页右下角那张表”人一眼就懂，但 Agent 很难稳定定位。

Agentic Office UI 把这两件事串成了一条简单清晰的流程：

```mermaid
flowchart LR
  A["预览 Office 文件"] --> B["选中文字、单元格、对象或区域"]
  B --> C["生成精确引用"]
  C --> D["你的应用把指令和引用发给 Agent"]
  D --> E["审阅修改建议，或重新加载结果并回到原位置"]
  E --> B
```

引用负责说清**你要改哪里**，自然语言负责说清**你想怎么改**。

## 这个库提供什么

- **五种格式的浏览器组件**：DOCX、XLSX、PPTX、PDF 和 OFD 的查看器、编辑器，以及方便嵌进自己界面的纯文档画布。
- **精确引用**：带上文档版本号、语义定位、内容片段、统一坐标区域和可靠度，发给大模型时既准确又省 token。
- **顺手的选择方式**：可以选文字、表格范围、图形对象、整行整列、页面、幻灯片，也可以直接框选任意区域。
- **改完还能找回原处**：文档修改或重新加载后，仍能根据引用重新定位并滚动到对应位置。
- **可选的 Agent 运行时**：`@arcships/office-agent` 提供 91 个分格式工具、修改建议对比审阅、PNG 截图、双坐标（`px` / `norm` / 原生单位），以及 JSON-RPC/MCP/WebMCP 通信支持。
- **隔离的样式与基础组件**：样式限定在 `[data-office-theme]` / `[data-office-app]` 下，采用细边框（0.5px）风格，内置 Kubai Icons 和可自由组合的选择基础组件。
- **不依赖框架的核心包**：共享类型、接口和纯函数放在 `@arcships/office-interaction`，每种格式的引用转换和对应文档模型放在一起。

## 支持的格式

五种核心格式共用统一的 **51 种格式自动识别逻辑**（优先读取文件头判断真实格式），覆盖现代 OOXML（15 种）、WPS 和传统 OLE2/CFBF（`.wps`、`.et`、`.dps`、`.doc`、`.xls`、`.ppt`）、文本与标记表格（`.csv`、`.tsv`、`.rtf`、HTML/MHTML/XML）、开放文档（`.odt` 只读、`.ods`、`.odp`）、国标 GB/T 33190-2016 OFD，以及 Apple iWork（`.pages`、`.numbers`、`.key` 内嵌预览提取）。

| 格式 | 查看与编辑能力 | 引用目标 |
|---|---|---|
| DOCX | 查看、编辑、分页显示、搜索、缩略图、批注、修订（`<w:ins>`/`<w:del>`）、表单域、导入导出；`.odt` 等开放文本文档支持只读打开 | 精确文字、页面、页面区域 |
| XLSX | 工作表、实时 WASM 公式计算、WPS `DISPIMG` 单元格图片、图表（含 chartEx）、透视表/切片器、范围选择、编辑、批注、超链接、表格、条件格式、数据验证、冻结窗格、撤销重做 | 工作表、单元格、范围、行、列、图表、工作表区域 |
| PPTX | 连续预览、缩略图、搜索、对象事件、时间轴动画播放、`morph`/切换效果、音视频播放、激光笔/画笔演讲者视图、全屏与编辑 | 幻灯片、图形里的文字、可见对象、组合层级、幻灯片区域 |
| PDF | PDFium WASM 渲染、翻页、缩放、旋转、缩略图、搜索、文字选择、中文缺字修复、AcroForm 表单填写、批注、永久脱敏、增量保存、下载 | 按字符精确范围、页面、页面区域 |
| OFD | GB/T 33190-2016 解析渲染、GB/T 38540-2020 电子签章结构校验、`CGTransform` 字符映射、大纲、自定义 XML 标引、批注、增量保存（不破坏已有签章）、导出 PDF | 大纲、标引、页面与批注 |

每种格式的定位信息都直接对应底层文档模型，人工点选和 Agent 自动操作共用同一套规则。

## 快速开始

按需安装用到的包：

```bash
pnpm add @arcships/vue-docx @arcships/docx-core
pnpm add @arcships/vue-xlsx @arcships/xlsx-core
pnpm add @arcships/vue-pdf
pnpm add @arcships/vue-pptx @arcships/pptx-core
pnpm add @arcships/vue-ofd @arcships/ofd-core
pnpm add @arcships/office-agent
```

直接挂载查看器，并引入样式：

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

其他格式的开箱组件分别是 `DocxViewer`、`XlsxViewer`、`PdfViewer`、`OfdViewer` 和 `CsvViewer`。

## 把用户选择变成引用

统一引用 API 随 `0.11.0` 发布线提供。如果你的应用需要直接导入共享类型或纯函数，把 `@arcships/office-interaction` 写进依赖即可。

```vue
<script setup lang="ts">
import { shallowRef } from "vue"
import type { OfficeReferenceConfirmEvent } from "@arcships/office-interaction"
import { XlsxSheetSurface, useXlsxViewerController } from "@arcships/vue-xlsx"

const props = defineProps<{ file: ArrayBuffer }>()
const controller = useXlsxViewerController({
  file: props.file,
  fileName: "budget-2026.xlsx",
})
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

文档画布只负责抛出精确引用，你的应用可以把它接进聊天输入框、命令面板、多引用列表或工具调用参数里。

关于 `content`、`object`、`region` 三种选择模式、事件、实例方法和状态归属，见 [引用选择接入指南](docs/guide/reference-selection.md)。

## 常见使用场景

- **AI 文档审阅助手**：把 `DocxEditor` / `XlsxViewer` 和 `@arcships/office-agent` 的 `review` 模式搭在一起，Agent 先给出修订、单元格修改或批注建议，你在文档里逐条接受或拒绝。
- **多格式文档工作台**：用统一的 51 种格式识别入口，在同一套响应式界面（桌面 / 平板 / 手机）里打开 OOXML、WPS（`.wps`/`.et`/`.dps`）、ODF、OLE2、PDF、OFD 和 iWork 文件。
- **自定义界面和播放器**：用 `DocxDocumentSurface`、`XlsxSheetSurface`、`PdfSurface` 或 `usePptxDocument` + `usePptxPlayback` + `PptxStage`，套上你自己的工具栏、批注栏或演讲界面。
- **保留签章的 OFD 与永久脱敏的 PDF**：校验 GB/T 38540-2020 电子签章结构，并以增量方式保存 OFD（不改动已签章页面的字节 SHA-256）；在 PDF 里完成标记脱敏（`mark_redaction`）到彻底清除内容（`apply_redactions`）的完整流程。

## 选择合适的接入层级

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

## 包列表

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

12 个公开包统一在 `0.11.0` 发布版本线上。PPTX 两个包从 `0.3.0` 开始公开，`0.4.0` 增加了最小组合接口；OFD 两个包从 `0.10.0` 开始加入，`@arcships/office-agent` 从 `0.11.0` 开始加入。

`@arcships/xlsx-core` 已经把 patched `duke-sheets 0.1.24` WASM 打包在一起，业务页面只需装这一个依赖就能运行公式引擎。

## 能力边界

Agentic Office UI 把核心能力分成三层，方便你按需引入，并通过清晰的接口对接自己的业务系统：

| 层次 | 提供的能力 | 扩展接口 / 规则 |
|---|---|---|
| **核心 Vue 视图层**（`@arcships/vue-*`、`@arcships/*-core`、`@arcships/office-interaction`、`@arcships/vue-ui`） | 五种格式的渲染和编辑、Design System v2 工具栏、Kubai Icons、引用选择、重新定位、能力说明、结构化错误，以及随包附带的 Worker/WASM 文件 | `@reference-confirm`、`selection-mode`、`resolve` / `describe`、`captureReferencePreview()`（未挂载截图方法时返回 `CAPTURE_UNSUPPORTED`）、PDF 公开文件体积上限 `50 MiB`（`PDF_TOO_LARGE`） |
| **可选 Agent 运行时**（`@arcships/office-agent`） | 浏览器和 Node 纯逻辑会话、42 个 JSON-RPC 2.0 方法、MCP（`2025-03-26`）与 WebMCP、6 种浏览器通信方式、91 个分格式工具、修改建议审阅（`review` / `immediate`）、`office/capturePreview` PNG + 双坐标 + 编号标注、不用 `eval` 的 Batch DSL v2.0 | `runtime.attach(session, { capturePreview })`、`policy`（`readOnly`、`deniedTools`、`onBeforeMutate`）、`toOpenAITools` / `toAnthropicTools` / `toGeminiTools`、`sampleMedia` 抽帧或语音转写回调 |
| **你的应用：AI 对话与大模型编排** | 聊天界面、提示词管理、已选引用列表、模型选择和 Agent 循环 | 监听 `OfficeReferenceConfirmEvent`、读取 MCP 资源（`office://sessions/{id}/*`），并用 `dispatchLlmToolCall()` 分发工具调用 |
| **你的应用：存储与多人协作** | 登录鉴权、云端保存、历史版本、冲突合并与多人同步 | `openOfficeSession(bytes)` / `office/exportBytes`，以及基于 `expectedRevision` 的防并发覆盖（`REVISION_CONFLICT`） |
| **你的应用：OCR 与视觉识别** | 扫描件 PDF 文字识别、图片理解、语音转写（ASR）和自定义缩略图处理流程 | `office/capturePreview`、`office/extractMedia`、`office/sampleMedia` 回调 |
| **你的应用：CA 签章验真** | 证书链密码学验签、时间戳校验与吊销状态（OCSP/CRL）查询 | 配合内置的 GB/T 38540-2020 结构校验（`verify_ofd_seals`）和签章页完整性保护一起使用 |

PDF 对外公开的文件体积上限为 `50 MiB`，超出时返回错误码 `PDF_TOO_LARGE`。

## 开源评测基准与标准

为了方便大家独立验证渲染效果、编辑准确度和 Agent 工具接口，仓库公开了完整的评测基准和规范文档：

- **[`benchmarks/`](benchmarks/README.zh-CN.md)** — 7 个评测赛道和体验评分项，运行 `node benchmarks/run.mjs` 即可复测；总索引见 [`benchmarks/catalog.json`](benchmarks/catalog.json)，机器可读的工具 Schema 见 [`benchmarks/schemas/office-agent-tools.schema.json`](benchmarks/schemas/office-agent-tools.schema.json)。
- **[渲染与协作操作规范（`v0.11.0`）](docs/standards/rendering-and-operations-standard.md)** — 五种格式的渲染要求、按内容自动识别 51 种格式、Design System v2 与 Kubai Icons 规范、人机协作编辑、只改编辑部分保留原文件字节，以及发布检查项。
- **[Office Agent 工具与协议 Schema（`v0.11.0`）](docs/api/office-agent-tool-schema.md)** — 从构建产物直接提取的 42 个 JSON-RPC 2.0 方法（含 27 个内置 MCP `office_*` 工具）、91 个分格式工具（DOCX 23 / XLSX 21 / PPTX 22 / OFD 10 / PDF 15）、Batch DSL v2.0 与 20 个错误码。

## 文档

- [开始使用](docs/guide/getting-started.md)
- [引用选择接入指南](docs/guide/reference-selection.md)
- [DOCX 指南](docs/guide/docx.md)
- [XLSX 指南](docs/guide/xlsx.md)
- [PDF 指南](docs/guide/pdf.md)
- [PPTX 指南](docs/guide/pptx.md)
- [组件手册](docs/components/README.md)
- [公开 API 规范](docs/api/public-api-contract.md)
- [开源评测基准套件](benchmarks/README.zh-CN.md)
- [渲染与协作操作规范（v0.11.0）](docs/standards/rendering-and-operations-standard.md)
- [Office Agent 工具与协议 Schema（v0.11.0）](docs/api/office-agent-tool-schema.md)
- [对象语义与选择设计](docs/product/object-semantics-and-selection.md)
- [对象引用与选择技术设计](docs/product/object-reference-and-selection-technical-design.md)
- [完整文档索引](docs/INDEX.md)

## 质量与发布标准

每个候选版本发版前都会按真实包边界跑完下面这些检查：

- TypeScript 与 Vue 类型检查；
- 全工作区构建；
- 单元测试和组件行为测试；
- 真实浏览器测试和压力流程；
- 两份隔离源码的可复现构建；
- 12 个 npm 压缩包在工作区外独立安装；
- Vue 与浏览器兼容性矩阵；
- 文档检查、图标规则和发版就绪检查。

验证细节见 [VERIFICATION.md](VERIFICATION.md)，更新记录见 [RELEASE_NOTES.md](RELEASE_NOTES.md)。

## 本地开发

当前验证环境基线为 Node.js `22.13.0` 和 pnpm `9.0.6`，浏览器测试还会用到 `requirements-ci.txt` 里的 Python 依赖。

```bash
pnpm install --frozen-lockfile
pnpm dev
pnpm typecheck
pnpm build
pnpm test
```

运行完整发版检查：

```bash
pnpm test:release
```

## 参与贡献

欢迎提 Issue 和范围清晰的 Pull Request。提交 PR 前请：

1. 说清楚对应的使用场景和涉及的文件格式；
2. 把具体业务状态留在你的应用层，保证核心选择组件足够通用；
3. 在合适的层级补上测试，改了公开 API 时同步验证真实包导入；
4. 运行 `pnpm check`，并更新相关指南或 API 说明。

遇到 Bug、兼容问题或有新想法，请在 [GitHub Issues](https://github.com/arcships/agentic-office-ui/issues) 反馈，复现时尽量附上最小的测试文件。

## 致谢

DOCX 和 XLSX 的实现参考了公开的 Extend UI / Extend AI React 包。上游来源、对比提交和署名见 [docs/upstream-extend-ui.md](docs/upstream-extend-ui.md)。本项目是独立的 Vue 3 实现，各包里保留了对应的许可证声明。

## 许可证

[Apache License 2.0](LICENSE)
