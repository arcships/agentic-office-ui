import type { DocPageDef } from "../types"

export const AGENT_UI_API_DOCS: DocPageDef[] = [
  // =========================================================================
  // 1. reference-selection
  // =========================================================================
  {
    slug: "reference-selection",
    group: "Agent 与交互",
    title: "可视化引用选择",
    enTitle: "Visual Reference Selection",
    description:
      "把五种格式里的文字、对象或框选区域转成可校验、可重新定位的引用事件。",
    accent: "neutral",
    packages: ["@arcships/office-interaction", "@arcships/vue-ui"],
    demoRoute: "/docx-surface",
    sections: [
      {
        id: "overview",
        title: "常见用法与职责分工",
        blocks: [
          {
            type: "p",
            text: "做 AI 文档应用时，用户经常需要在文档里点选一段话、一个单元格或一块区域，再把它发给对话或挂成批注。五种格式的 Surface（DOCX / XLSX / PPTX / PDF / OFD）都实现了统一的 `OfficeReferenceSurfaceProps` 与 `OfficeReferenceSurfaceExposed`：点击命中、切换嵌套候选、框选区域和派发确认事件都在组件内处理好，你的应用只需要监听事件并决定怎么用。",
          },
          {
            type: "install",
            packages: ["@arcships/office-interaction", "@arcships/vue-ui"],
            title: "安装引用接口与选择组件",
          },
          {
            type: "table",
            headers: ["常见场景", "推荐选择模式", "你的应用怎么接"],
            rows: [
              [
                "选中内容 → 发给 AI 对话",
                "`content` / `object`",
                "监听 `@reference-confirm`，把 `reference` 和 `snapshot` 加进输入框的引用标签列表",
              ],
              [
                "审阅批注跳回原文",
                "`object` / `content`",
                "保存 `serializeOfficeObjectReference(event.reference)`；点击批注时先调用 `resolveReference`，再调用 `scrollToReference`",
              ],
              [
                "扫描件 PDF / 版面框选截图",
                "`region`",
                "拖拽得到归一化矩形（`[0..1]`），需要时调用 `captureRegion()` 截下图片发给多模态模型",
              ],
            ],
          },
          {
            type: "table",
            headers: ["负责什么", "所属包", "主要接口 / 组件"],
            rows: [
              [
                "命中接口、候选切换和纯函数状态机",
                "@arcships/office-interaction",
                "`createOfficeSelectionSessionState` / `applyOfficeSelectionKeyboard` / `confirmOfficeCandidate`",
              ],
              [
                "轮廓高亮、区域框选和标注基础组件",
                "@arcships/vue-ui",
                "`OfficeObjectOutlineLayer` / `OfficeRegionSelector` / `OfficeRegionAnnotator`",
              ],
              [
                "按格式生成 Locator、读取描述和重新定位",
                "各格式包（vue-docx / vue-xlsx 等）",
                "`hitTest` / `describeReference` / `resolveReference` / `scrollToReference`",
              ],
              [
                "管理引用列表、多选规则和对话流程",
                "你的应用",
                "监听 `confirm` 事件，自己接对话上下文、审阅流或表单",
              ],
            ],
          },
          {
            type: "callout",
            variant: "tip",
            title: "按需接入对话和审阅界面",
            text: "用户确认选择后，组件只会发出一次 `OfficeReferenceConfirmEvent`（里面带着 `additiveRequested`，方便判断有没有按住 Shift / Cmd）。你可以直接把它放进自己的聊天输入框、挂成批注锚点，或者传给 `@arcships/office-agent` 的会话工具发起修改建议。完整类型见 [Agent 与交互 API](/#/docs/api-agent-interaction)。",
          },
        ],
      },
      {
        id: "selection-modes",
        title: "三种选择模式与状态机",
        blocks: [
          {
            type: "p",
            text: "Surface 根据受控 prop `selectionMode`（类型 `OfficeSelectionMode`）来解释用户的下一次鼠标或键盘操作。内部阶段 `phase` 会在 `idle` / `pointing` / `choosing` / `drawing` 之间按固定规则切换：",
          },
          {
            type: "table",
            headers: ["模式", "适合场景", "操作方式与产出", "状态阶段（`phase`）"],
            rows: [
              [
                "`content`",
                "选中文字、单元格值或公式",
                "拖选文字或单元格，生成 `text-range` / `cell` / `cell-range` 引用",
                "`idle -> pointing`",
              ],
              [
                "`object`",
                "选中段落、表格、行/列、图表系列、形状、批注或印章",
                "悬停看轮廓，点击或用键盘切换嵌套候选，确认单个对象引用（最多显示 20 个可见候选）",
                "`idle -> pointing -> choosing`",
              ],
              [
                "`region`",
                "跨对象、扫描件 PDF 或不好拆分版面的区域截图",
                "拖拽画归一化矩形（`[0..1]`）或工作表锚点区域（`SheetRegionPoint`），生成 `manual-region`",
                "`idle -> drawing`",
              ],
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "用纯函数驱动候选切换和键盘确认",
            code: `import {
  applyOfficeSelectionKeyboard,
  confirmOfficeCandidate,
  createOfficeSelectionSessionState,
  type OfficeReferenceCandidatePreview,
} from "@arcships/office-interaction"

declare const candidates: readonly OfficeReferenceCandidatePreview[]

// 1. 初始化对象选择状态（纯数据，不依赖框架）
let state = createOfficeSelectionSessionState({
  mode: "object",
  candidates,
})

// 2. 处理键盘操作（next/previous-candidate、enter-child、return-parent、dismiss、cancel）
const keyResult = applyOfficeSelectionKeyboard(state, { key: "ArrowDown" })
if (keyResult.handled) {
  state = keyResult.state
}

// 3. 确认当前候选并生成单次 OfficeReferenceConfirmEvent，同时清空临时候选
const { event, state: nextState } = confirmOfficeCandidate(state, {
  referenceId: crypto.randomUUID(),
  trigger: "keyboard",
  additiveRequested: false,
})

state = nextState
console.log("confirmed reference:", event.reference, event.snapshot)`,
          },
          {
            type: "callout",
            variant: "info",
            title: "框选起点和截图释放",
            text: "`region` 模式下，起点会通过 `OfficeRegionDraftStart`（区分 `page` / `slide` / `sheet` 三种空间）发出，零面积的误拖会自动忽略。如果用了 `captureRegion()` 截图，在替换或组件卸载时记得调用 `releaseRegionCapture(capture)` 释放 Object URL。",
          },
        ],
      },
      {
        id: "confirm-event-validation",
        title: "序列化与运行时校验",
        blocks: [
          {
            type: "p",
            text: "`OfficeReferenceConfirmEvent` 里的 `reference` 是 `schemaVersion: 1` 的强类型联合（通过 `format` 区分 `docx` / `xlsx` / `pptx` / `pdf` / `ofd`），里面带着文档版本号、对象类型、各格式专用的 `locator`、用于重定位的 `fingerprint`，以及定位准确度 `reliability`。",
          },
          {
            type: "code",
            lang: "ts",
            title: "核心数据结构（@arcships/office-interaction）",
            code: `interface OfficeReferenceConfirmEvent {
  reference: OfficeObjectReference // schemaVersion: 1, format, kind, locator, reliability
  snapshot?: OfficeReferenceSnapshot // { label, path, content?: { text?, value?, formula?, truncated? } }
  trigger: "pointer" | "keyboard" | "touch" | "programmatic"
  additiveRequested: boolean // 按住 Shift / Cmd 时，提示业务页面把引用追加到列表
}

interface OfficeDocumentRevision {
  format: "docx" | "xlsx" | "pptx" | "pdf" | "ofd"
  documentId: string
  revision: string
  contentDigest?: \`sha256:\${string}\`
}

interface OfficeObjectReliability {
  semantic: ReliabilityDimension   // "exact" | "likely" | "uncertain" | "unknown"
  boundary: ReliabilityDimension
  hierarchy: ReliabilityDimension
  relocation: ReliabilityDimension
}`,
          },
          {
            type: "code",
            lang: "ts",
            title: "跨进程传输与保存前校验",
            code: `import {
  deserializeOfficeObjectReference,
  OfficeInteractionValidationError,
  parseOfficeObjectReference,
  parseOfficeReferenceConfirmEvent,
  serializeOfficeObjectReference,
} from "@arcships/office-interaction"

export function persistConfirmedEvent(rawEvent: unknown): string {
  // 校验 trigger、schemaVersion、format，以及 kind 和 locator 是否匹配
  const validated = parseOfficeReferenceConfirmEvent(rawEvent)
  // 键名按固定顺序序列化成 JSON，方便算哈希去重和做快照对比
  return serializeOfficeObjectReference(validated.reference)
}

export function restoreReference(jsonText: string) {
  try {
    const ref = deserializeOfficeObjectReference(jsonText)
    return parseOfficeObjectReference(ref)
  } catch (error) {
    if (error instanceof OfficeInteractionValidationError) {
      console.error("引用校验失败：", error.issues)
    }
    throw error
  }
}`,
          },
          {
            type: "ul",
            items: [
              "严格白名单校验：出现未知字段会报 `INVALID_VALUE`，`format` 和 `locator` 不匹配会报 `FORMAT_MISMATCH` 或 `KIND_LOCATOR_MISMATCH`。",
              "`fingerprint` 里存有 `exactText` / `prefixText` / `suffixText` / `objectName` / `contentHash` / `ancestorKeys`（文本最长 256 字符），文档改过以后靠它重新找回位置。",
              "统一错误码 `OfficeReferenceErrorCode`：`INVALID_REFERENCE`、`REVISION_CHANGED`、`HIT_TEST_FAILED`、`DESCRIBE_FAILED`、`RESOLVE_FAILED`、`CAPTURE_UNSUPPORTED`、`CAPTURE_LIMIT_EXCEEDED`、`PROVIDER_FAILED`、`ABORTED`。",
            ],
          },
        ],
      },
      {
        id: "relocation-flow",
        title: "文档改过之后怎么重新定位",
        blocks: [
          {
            type: "p",
            text: "文档经过编辑、重新排版或再次打开后，按 `resolveReference` → `describeReference` → `scrollToReference` 三步找回目标并读取最新内容：",
          },
          {
            type: "ol",
            items: [
              "调用 `surface.resolveReference(reference)`，看看引用在当前版本里还能不能找到（返回 `ResolveReferenceResult`）。",
              "状态是 `exact` 或 `relocated` 时，用返回的最新 `reference` 调用 `describeReference(nextRef, signal)`，拿到当前的文字、值、公式和摘要。",
              "状态是 `ambiguous` 时，把候选列表交给用户挑一个；状态是 `not-found` / `unsupported` 时，保留原来的 `snapshot` 方便查看历史记录。",
              "调用 `surface.scrollToReference(resolvedRef)`，Surface 会自动加载对应页面、工作表或幻灯片，并滚动高亮到可视区域。",
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "引用重定位与跳转辅助函数",
            code: `import type {
  OfficeObjectReference,
  OfficeReferenceSurfaceExposed,
} from "@arcships/office-interaction"

export async function jumpToSavedReference(
  surface: OfficeReferenceSurfaceExposed,
  savedRef: OfficeObjectReference,
  signal?: AbortSignal,
) {
  const resolved = await surface.resolveReference(savedRef)

  switch (resolved.status) {
    case "exact":
    case "relocated": {
      const descriptor = await surface.describeReference(resolved.reference, signal)
      await surface.scrollToReference(resolved.reference)
      return {
        ok: true as const,
        status: resolved.status,
        reasonCodes: resolved.status === "relocated" ? resolved.reasonCodes : [],
        descriptor,
      }
    }
    case "ambiguous":
      return {
        ok: false as const,
        status: "ambiguous" as const,
        candidates: resolved.candidates,
      }
    case "not-found":
    case "unsupported":
      return {
        ok: false as const,
        status: resolved.status,
        reasonCode: resolved.reasonCode,
      }
  }
}`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "查看完整类型签名",
            text: "状态机函数、引用类型联合和序列化工具的完整签名见 [Agent 与交互 API](/#/docs/api-agent-interaction)。",
          },
          {
            type: "demo-card",
            title: "DOCX Surface 引用选择演示",
            desc: "在真实 DOCX 页面上试试 content / object / region 三种选择模式、嵌套候选切换和重定位高亮。",
            to: "/docx-surface",
            accent: "docx",
            cta: "打开 DOCX Surface",
          },
          {
            type: "demo-card",
            title: "XLSX Surface 引用选择演示",
            desc: "在电子表格上试试单元格、区域、表格行/列、图表系列和绘图对象的引用与跳转。",
            to: "/xlsx-surface",
            accent: "xlsx",
            cta: "打开 XLSX Surface",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 2. office-agent
  // =========================================================================
  {
    slug: "office-agent",
    group: "Agent 与交互",
    title: "内存级 Agent 运行时与 MCP",
    enTitle: "In-Memory Agent Runtime & MCP",
    description:
      "统一管理五种格式的内存会话、修改建议审阅、MCP 接入和 6 种浏览器通信方式。",
    accent: "neutral",
    badge: "42 RPC · 6 TRANSPORTS",
    packages: [
      "@arcships/office-agent",
      "@arcships/office-interaction",
      "@arcships/docx-core",
      "@arcships/xlsx-core",
      "@arcships/pptx-core",
      "@arcships/ofd-core",
      "@arcships/vue-pdf",
    ],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "scenarios-highlights",
        title: "适用场景与核心能力",
        blocks: [
          {
            type: "p",
            text: "`@arcships/office-agent` 是一个不依赖框架的内存版 Agent 运行时。它提供 JSON-RPC 2.0 / MCP 接口（42 个 RPC 方法、27 个内置 MCP 工具）、三家大模型的工具适配器，以及 6 种浏览器通信方式。前台页面配合和 Node.js / Worker 后台脚本用同一套接口就行。",
          },
          {
            type: "install",
            packages: ["@arcships/office-agent"],
            title: "安装 Agent 运行时（按需搭配对应格式核心包）",
          },
          {
            type: "table",
            headers: ["使用场景", "推荐入口", "解决什么问题"],
            rows: [
              [
                "后台脚本与批量处理",
                "`openOfficeSession`",
                "配合 `await using` 自动释放；在 Node.js / Worker 里不渲染界面也能读取、事务修改并原样导出",
              ],
              [
                "实时页面里的 AI 审阅配合",
                "`createOfficeAgentRuntime().attach()`",
                "接上已经打开的编辑器会话；`review` 模式会生成修改建议，接受或拒绝都不用重新加载整个文件",
              ],
              [
                "接入 OpenAI / Anthropic / Gemini",
                "`toOpenAITools` / `toAnthropicTools` / `toGeminiTools`",
                "按会话名自动分发工具调用，把大体积 base64 从文本里拆出来，单独返回图片和音频块",
              ],
              [
                "MCP / WebMCP / iframe 通信",
                "`@arcships/office-agent/transports`",
                "共用同一套 Bridge 和权限规则，直接对接 MCP 客户端、跨标签页和反向 WebSocket 连接",
              ],
            ],
          },
          {
            type: "ul",
            items: [
              "**不依赖 Vue**：纯 TypeScript 编写，可直接跑在 Node.js、Web Worker、Electron 主进程或纯 TS 浏览器页面里。",
              "**按文件内容自动识别格式**：内置 5 步识别流程，覆盖 50+ 种格式（含 WPS/ET/DPS、旧版 OLE2、ODF，以及从 Apple iWork 中提取预览 PDF）。",
              "**核心包按需加载**：`@arcships/docx-core`、`@arcships/xlsx-core`、`@arcships/pptx-core`、`@arcships/ofd-core` 和 `@arcships/vue-pdf/headless` 都是可选 peerDependency，打开哪种格式才加载哪种。",
              "**自带安全工具**：内置纯 TS 的 base64 编解码、PNG 编码、XML 良构校验器和 CFBF/MS-OVBA 只读解析器，全部按白名单规则执行，不使用 `eval`。",
            ],
          },
          {
            type: "table",
            headers: ["导入路径", "包含内容"],
            rows: [
              [
                "`@arcships/office-agent`",
                "Runtime、Bridge、LLM 适配器、`CanonicalHandle`、预览截图、音视频/时间轴/脚本管理，以及 `protocol` / `transports` 的再导出",
              ],
              [
                "`@arcships/office-agent/protocol`",
                "JSON-RPC 2.0 / MCP 类型、`OFFICE_AGENT_RPC_METHODS`（42 项）、`OFFICE_AGENT_RPC_ERROR_CODES`、权限/事件类型，以及纯 TS `bytesToBase64` / `base64ToBytes`",
              ],
              [
                "`@arcships/office-agent/transports`",
                "`createMcpHandler`、`registerWebMcpTools`、`connectWebSocketBridge`、`attachWindowMessageBridge`、`attachMessagePortBridge`、`attachBroadcastChannelBridge`、`mountGlobalBridge`",
              ],
            ],
          },
        ],
      },
      {
        id: "runtime-quickstart",
        title: "openOfficeSession 与 createOfficeAgentRuntime",
        blocks: [
          {
            type: "p",
            text: "只处理单个文件时，用 `openOfficeSession` 最简单，配合 `await using` 结束会自动释放。要同时管多个文档或配合编辑器界面，就用 `createOfficeAgentRuntime` 管会话和权限，再用 `createOfficeAgentBridge` 暴露 JSON-RPC 2.0 接口。",
          },
          {
            type: "code",
            lang: "ts",
            title: "单个文件的后台脚本（openOfficeSession）",
            code: `import { openOfficeSession } from "@arcships/office-agent"

await using session = await openOfficeSession(docxBytes, {
  fileName: "report.docx",
})

const tools = session.getAgentTools()
const txn = await session.applyAgentTransaction(
  {
    calls: [{ tool: tools[0].name, args: {} }],
    expectedRevision: session.getDocumentRevision()?.revision,
  },
  { mode: "review", author: "agent" },
)

if (txn.applied && txn.proposals.length > 0) {
  session.acceptAllProposals(txn.batchId)
}
const savedBytes = await session.toBytes()`,
          },
          {
            type: "code",
            lang: "ts",
            title: "多会话 Runtime、权限拦截与 RPC Bridge",
            code: `import {
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
} from "@arcships/office-agent"

const runtime = createOfficeAgentRuntime({
  maxSessions: 16,
  defaultMode: "review",
  policy: {
    readOnly: false,
    deniedTools: ["delete_slide"],
    onBeforeMutate: ({ sessionId, call }) => {
      console.log("mutating", sessionId, call?.tool)
      return true
    },
  },
})

// 1. 挂接实时编辑器会话（可选传入 capturePreview 截取当前画面）
const attached = runtime.attach(liveEditorSession, {
  sessionId: "active-ui",
  fileName: "contract.docx",
  capturePreview: () => ({
    width: 960,
    height: 540,
    mimeType: "image/png",
    base64: pngBase64,
    boxes: [],
  }),
})

// 2. 打开后台内存会话（按文件内容自动识别格式）
const bg = await runtime.open(xlsxBytes, { fileName: "budget.xlsx" })

// 3. 创建统一的 JSON-RPC 2.0 桥接层
const bridge = createOfficeAgentBridge(runtime)
const res = await bridge.handleRpc({
  jsonrpc: "2.0",
  id: 1,
  method: "office/listSessions",
})

runtime.detach(attached.sessionId)
await runtime.dispose()`,
          },
        ],
      },
      {
        id: "handles-proposals-conflicts",
        title: "对象编号、预览标注 [#k] 与审阅修改",
        blocks: [
          {
            type: "p",
            text: "读出来和写回去用同一个编号（`parseCanonicalHandle` / `formatCanonicalHandle`），加上预览图里的多套坐标（`pxBox` / `normBox` / `nativeBox`），视觉标注 `[#k]` 就能和编辑工具精准对上，模型不用靠像素去猜要改哪个对象。",
          },
          {
            type: "table",
            headers: ["格式", "`CanonicalHandle` 示例", "原生单位（`nativeBox.unit`）"],
            rows: [
              ["DOCX", "`docx:n3` / `docx:t0:r1:c2:p0`", "`twips`"],
              ["XLSX / XLSM", "`xlsx:Model!B2:B5`", "`emu` / cell range"],
              ["PPTX", "`pptx:s0:el5` / `pptx:s0:media:m1`", "`emu`"],
              ["OFD", "`ofd:p0:obj3`", "`mm`"],
              ["PDF", "`pdf:p0:annot2`", "`pt`"],
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "Proposal 审阅、防并发覆盖与撤销重做",
            code: `import {
  formatCanonicalHandle,
  parseCanonicalHandle,
} from "@arcships/office-agent"
import { OFFICE_AGENT_RPC_ERROR_CODES } from "@arcships/office-agent/protocol"

const parsed = parseCanonicalHandle("pptx:s0:el5")
const canonical = formatCanonicalHandle(parsed) // "pptx:s0:el5"

// 传入 expectedRevision 开启写入前版本检查；文档已被改过时返回 -32001 (REVISION_CONFLICT)
const res = await bridge.handleRpc({
  jsonrpc: "2.0",
  id: 2,
  method: "office/applyTransaction",
  params: {
    sessionId: bg.sessionId,
    mode: "review", // 或 "immediate"
    author: "copilot",
    expectedRevision: "rev-3",
    calls: [{ tool: "write_cells", args: { cells: [{ cell: "B2", value: 42 }] } }],
  },
})

if ("error" in res && res.error.code === OFFICE_AGENT_RPC_ERROR_CODES.REVISION_CONFLICT) {
  // 先调 office/getState 拿最新 revision 再重试
}

// 逐条接受或拒绝修改建议，以及统一撤销 / 重做
await bridge.handleRpc({ jsonrpc: "2.0", id: 3, method: "office/acceptProposal", params: { sessionId: bg.sessionId, proposalId: "prop_1" } })
await bridge.handleRpc({ jsonrpc: "2.0", id: 4, method: "office/rejectProposal", params: { sessionId: bg.sessionId, proposalId: "prop_2" } })
await bridge.handleRpc({ jsonrpc: "2.0", id: 5, method: "office/undo", params: { sessionId: bg.sessionId } })
await bridge.handleRpc({ jsonrpc: "2.0", id: 6, method: "office/redo", params: { sessionId: bg.sessionId } })`,
          },
          {
            type: "callout",
            variant: "info",
            title: "多套坐标与 [#k] 标注（office/capturePreview）",
            text: "开启 `includeDualCoordinates` 会同时返回 `pxBox`（画布像素）、`normBox`（`[0..1]`）和 `nativeBox`（`emu`/`mm`/`pt`/`twips`）。开启 `annotateMarks` 会把 `[#k]` 编号直接绑到 `CanonicalHandle` 上；传入 `region` 和 `maxDimension` 可以局部放大截图。没有 DOM 的 Node 环境会自动生成纯 TS 的 PNG 线框预览图。",
          },
        ],
      },
      {
        id: "llm-adapters",
        title: "OpenAI / Anthropic / Gemini 多模态适配器",
        blocks: [
          {
            type: "p",
            text: "内置适配器能把 `OfficeAgentToolDefinition` 直接转成三家大模型的工具声明，并用前缀（如 `sessionId__toolName`）把调用路由到对应的会话。返回结果时，会自动把图片和音频拆成各家的原生内容块，同时把文本 JSON 里超过 4096 字符的 base64 去掉，避免撑爆上下文。",
          },
          {
            type: "code",
            lang: "ts",
            title: "工具声明转换、调用分发与多模态结果包装",
            code: `import {
  dispatchLlmToolCall,
  toAnthropicToolResult,
  toAnthropicTools,
  toGeminiToolResult,
  toGeminiTools,
  toOpenAIToolResult,
  toOpenAITools,
} from "@arcships/office-agent"

const tools = session.getAgentTools()
const opts = { namespace: session.sessionId, compact: true }

// 1. 生成三家模型各自的工具定义
const openAiTools = toOpenAITools(tools, opts)
const anthropicTools = toAnthropicTools(tools, opts)
const geminiTools = toGeminiTools(tools, opts)

// 2. 分发模型发起的工具调用
const rawResult = await dispatchLlmToolCall(runtime, {
  name: \`\${session.sessionId}__read_workbook_summary\`,
  arguments: {},
})

// 3. 转成原生多模态消息体（自动去掉文本 JSON 里的大体积 base64）
const openAiMessage = toOpenAIToolResult("call_123", rawResult)
const anthropicBlock = toAnthropicToolResult("toolu_123", rawResult)
const geminiPart = toGeminiToolResult("read_workbook_summary", rawResult)`,
          },
        ],
      },
      {
        id: "browser-transports",
        title: "6 种浏览器通信方式",
        blocks: [
          {
            type: "p",
            text: "所有通信层都从 `@arcships/office-agent/transports` 导出，共用同一套 `OfficeAgentBridge` 和权限检查，覆盖 MCP 客户端、iframe 沙箱、多标签页、桌面反向连接和调试工具。",
          },
          {
            type: "table",
            headers: ["通信方式", "导出函数", "安全与功能特点"],
            rows: [
              [
                "MCP JSON-RPC 处理器",
                "`createMcpHandler(bridge, options)`",
                "支持 `initialize` / `ping` / `tools/list` / `tools/call` / `resources/list` / `resources/read`；27 个内置工具直接返回原生 `image`/`audio` 块",
              ],
              [
                "WebMCP（`navigator.modelContext`）",
                "`registerWebMcpTools(bridge, options)`",
                "自动检测浏览器是否支持，会话打开或关闭时同步注册、注销工具",
              ],
              [
                "WebSocket 反向连接",
                "`connectWebSocketBridge(bridge, options)`",
                "支持 `jsonrpc` 和 `mcp` 两种消息格式、自动重连（指数退避）和 `authToken` 校验",
              ],
              [
                "Window / MessagePort（`postMessage`）",
                "`attachWindowMessageBridge` / `attachMessagePortBridge` / `createMessagePortClient`",
                "支持 `Transferable` `ArrayBuffer` 零拷贝传输、严格的 `allowedOrigins` 白名单和 `onRejectedOrigin` 回调",
              ],
              [
                "BroadcastChannel（同源跨标签页）",
                "`attachBroadcastChannelBridge` / `createBroadcastChannelClient`",
                "不用服务端，直接在同一个浏览器的多个标签页间同步 Office 会话",
              ],
              [
                "全局调试入口（手动开启）",
                "`mountGlobalBridge(bridge, options)`",
                "按需挂到 `globalThis.__AGENTIC_OFFICE__`，支持 `authToken`，调用 `dispose()` 自动移除",
              ],
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "按需启用多种通信方式",
            code: `import {
  attachBroadcastChannelBridge,
  attachWindowMessageBridge,
  connectWebSocketBridge,
  createMcpHandler,
  mountGlobalBridge,
  registerWebMcpTools,
} from "@arcships/office-agent/transports"

// 1. MCP 标准处理器
const mcp = createMcpHandler(bridge, { includeBuiltInTools: true })

// 2. WebMCP（浏览器支持 navigator.modelContext 时自动注册）
const webMcp = registerWebMcpTools(bridge)

// 3. 反向 WebSocket 连接
const ws = connectWebSocketBridge(bridge, {
  url: "wss://agent.internal.example/office",
  mode: "mcp",
  authToken: sessionToken,
})

// 4. 跨 iframe postMessage（严格限制允许的来源）
const winHandle = attachWindowMessageBridge(bridge, {
  allowedOrigins: ["https://host.example.com"],
  authToken: sessionToken,
})

// 5. 同源跨标签页 BroadcastChannel
const bcHandle = attachBroadcastChannelBridge(bridge)

// 6. 自动化测试 / DevTools 手动挂载
const globalHandle = mountGlobalBridge(bridge, {
  propertyName: "__AGENTIC_OFFICE__",
  authToken: sessionToken,
})`,
          },
        ],
      },
      {
        id: "six-pillars-multimodal-scripts",
        title: "六类编辑能力、音视频与脚本管理",
        blocks: [
          {
            type: "p",
            text: "Runtime 在五种格式上统一提供 6 类能力（共 42 个 RPC 方法）和明确错误码（`-32001` 到 `-32015`，加上参数错误 `-32602`）：",
          },
          {
            type: "table",
            headers: ["模块", "常用 RPC 方法", "安全与完整性保障"],
            rows: [
              [
                "Pillar 1：创建与导出",
                "`office/createDocument` / `mergeTemplate` / `extractContent` / `exportBytes` / `exportOfdAsPdf`",
                "支持从 Markdown / JSON / 大纲新建文档；套模板时没改到的部分原样保留",
              ],
              [
                "Pillar 2：L1 查询",
                "`office/query` / `office/get`",
                "统一的跨格式选择器（`/body/p[N]`、`Sheet!A1:B5`、`slide[N] shape`、`/page[N]`、`seal`）",
              ],
              [
                "Pillar 3：L2 结构修改与批处理",
                "`office/mutate` / `office/batch`",
                "支持 `add` / `set` / `remove` / `move` / `swap` / `findReplace`；`atomic: true` 失败会自动回滚",
              ],
              [
                "Pillar 4：L3 直接读写底层 XML",
                "`office/rawListParts` / `office/rawGet` / `office/rawSet`",
                "纯 TS 检查 XML 是否合法（`-32010`）、拦截路径穿越（`-32004`），并保护 OFD 签章文件",
              ],
              [
                "Pillar 5：自检与能力查询",
                "`office/validate` / `office/capturePreview` / `office/describe` / `office/getCapabilities`",
                "检查 F01–F10 常见故障（关系断链、XML 损坏、公式报错、版面溢出、OFD 缺资源）",
              ],
              [
                "音视频与时间轴",
                "`office/listMedia` / `inspectMedia` / `extractMedia` / `readMedia` / `replaceMedia` / `updateMediaPlayback` / `sampleMedia` / `inspectTimeline` / `updateTimeline`",
                "MCP 下单独返回原生 `image` / `audio` 块；支持解析 WebVTT 字幕（`parseWebVtt`）和原样替换媒体文件",
              ],
              [
                "四类嵌入式脚本管理",
                "`office/listScripts` / `office/readScript` / `office/stripScripts` / `office/runBatchScript`",
                "Class A（域代码/公式/Power Query M）、Class B（PDF AcroForm JS）、Class C（`vbaProject.bin` 纯 TS 只读提取）、Class D（白名单批量 DSL，带 `maxSteps` / `maxMs` 限制和失败回滚）",
              ],
            ],
          },
          {
            type: "callout",
            variant: "warning",
            title: ".xlsm 宏默认原样保留，需要时可手动清理",
            text: "`@arcships/xlsx-core` 默认把 `.xlsm` 里的 `xl/vbaProject.bin`、`customXml/**` 和宏 Content-Type 原样保留，并在 `office/getCapabilities` 里提示 `MACRO_PRESERVED_READONLY`。如果业务入库需要去掉可执行代码，可以调用 `office/stripScripts` 并传入 `kind: \"vba\" | \"pdf_js\" | \"all_executable\"`。",
          },
          {
            type: "callout",
            variant: "tip",
            title: "继续查阅",
            text: "完整 TypeScript 类型签名见 [Agent 与交互 API](/#/docs/api-agent-interaction)；42 个 JSON-RPC 方法、27 个内置 MCP 工具、91 个格式会话工具和 20 个错误码见 [Agent Tool Schema 参考](/#/docs/agent-tool-schema)；评测标准和复现命令见 [开源评测集与基准测试](/#/docs/benchmarks)。",
          },
          {
            type: "demo-card",
            title: "Agent 工作台演示",
            desc: "在浏览器里体验多格式会话接入、修改建议 diff、工具调用记录和 MCP 通信调试面板。",
            to: "/agent-workspace",
            accent: "neutral",
            cta: "进入 Agent 工作台",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 3. vue-ui
  // =========================================================================
  {
    slug: "vue-ui",
    group: "通用 UI 与定制",
    title: "通用 UI 组件与 Blocks",
    enTitle: "Shared UI Components & Blocks",
    description:
      "介绍 10 个常用文档业务 Block、共享工具栏框架和基础界面组件。",
    accent: "neutral",
    packages: ["@arcships/vue-ui", "@arcships/office-interaction"],
    demoRoute: "/components",
    sections: [
      {
        id: "business-blocks",
        title: "10 个常用文档业务 Blocks",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-ui` 提供 10 个开箱即用的文档业务 Block 组件。样式全部使用 `--office-*` 变量和作用域 CSS，不会覆盖全局样式，可以直接放进已有的 Vue 3 / Tailwind / Element / Ant Design 项目里。",
          },
          {
            type: "install",
            packages: ["@arcships/vue-ui", "@arcships/office-interaction"],
            title: "安装通用 UI 组件库",
          },
          {
            type: "table",
            headers: ["组件", "主要用途与功能", "配套导出 / 使用提示"],
            rows: [
              [
                "`CsvViewer`",
                "只读 CSV / TSV 预览；支持 UTF-8/UTF-16 BOM、RFC 4180、自动识别分隔符、虚拟滚动和搜索高亮",
                "可直接复用 `parseCsvText` / `decodeCsvBuffer` / `serializeCsv`，放到 Worker 或脚本里预处理数据",
              ],
              [
                "`FileSystem`",
                "仿 Finder 的文件浏览器；支持 `icons` / `list` / `columns` / `gallery` 四种视图、筛选排序和键盘导航",
                "用 `#preview` 插槽嵌入 `DocxViewer` / `XlsxViewer` / `PdfViewer`；搭配 `buildFileSystemIndex` 加快检索",
              ],
              [
                "`SchemaBuilder`",
                "结构化提取 Schema 编辑器；支持嵌套 object / array、枚举、拖拽和键盘排序、表单/JSON 双视图",
                "搭配 `parseJsonSchema` / `serializeSchemaBuilderSchema` / `validateSchemaBuilderSchema` 完成导入、校验和保存",
              ],
              [
                "`FileUpload`",
                "拖拽上传组件；内置 MIME、扩展名和大小校验，可选文件列表",
                "监听 `files-accepted` 交给对应查看器打开，监听 `files-rejected` 给用户提示原因",
              ],
              [
                "`FileThumbnail`",
                "文档和图片缩略图卡片；支持自定义宽高比、加载态、失败占位和渐显效果",
                "适合搭配 `FileSystem` 画廊视图或文档拆分列表使用",
              ],
              [
                "`SignaturePad`",
                "手写和打字电子签名板（基于 `signature_pad`）；支持清空、确认、预览和压感笔输入",
                "通过 `v-model:signature` 拿到签名结果，直接贴进 PDF / OFD 印章或表单域",
              ],
              [
                "`ESignatureFields`",
                "电子签名字段审阅和签署面板；区分 Signed / Unsigned 状态，支持预览导出",
                "可以按顺序引导签署人跳到下一个未签字段",
              ],
              [
                "`BoundingBoxCitations`",
                "OCR / LLM 引用框标注和核对面板；支持 Actual / Expected 对比和页面高亮联动",
                "选中某个字段时，页面同步高亮对应区域，适合票据和字段审核",
              ],
              [
                "`LayoutBlocks`",
                "OCR 版面块列表与页面叠加层；显示块类型、置信度、页码和安全的 Markdown 预览",
                "可以叠在 PDF / OFD 页面上，方便人工检查版面识别结果",
              ],
              [
                "`DocumentSplits`",
                "文档拆分结果管理；带缩略图预览、增删，以及拖拽/键盘调整顺序",
                "适合把多页扫描件拆分成多份独立单据",
              ],
            ],
          },
        ],
      },
      {
        id: "shared-office-chrome",
        title: "共享界面框架（Design System v2）",
        blocks: [
          {
            type: "p",
            text: "五种格式的查看器和编辑器共用一套工具栏和面板框架：统一的细边框（`0.5px`）、键盘导航、三档响应式折叠，以及明暗主题切换。如果你想自己搭编辑器布局，也可以直接拿下面这些组件来拼：",
          },
          {
            type: "table",
            headers: ["组件", "负责什么", "常用 Props / 事件"],
            rows: [
              [
                "`OfficeRibbon`",
                "顶部 Ribbon / Viewer 双模式工具栏；含选项卡、分组、撤销/重做/保存按钮和移动端折叠",
                "`tabs` / `activeTab` / `variant` (`\"ribbon\" | \"viewer\"`) / `navOpen` / `inspectorOpen` / `canUndo` / `canRedo` / `canSave`",
              ],
              [
                "`OfficeNavPane`",
                "左侧导航栏（大纲、缩略图、工作表、书签）；支持 `docked` 停靠和 `overlay` 浮层遮罩",
                "`open` / `tabs` / `activeTab` / `presentation` (`\"docked\" | \"overlay\"`) / `width`",
              ],
              [
                "`OfficeInspectorPane`",
                "右侧检查器面板（属性、批注、修订、对象列表）；支持桌面停靠、右侧浮层和移动端 `bottom-sheet`",
                "`tabs` / `activeTab` / `presentation` (`\"docked\" | \"overlay-right\" | \"bottom-sheet\"`) / `scopeLabel`",
              ],
              [
                "`OfficeSelectionOverlay`",
                "配合 `text` / `range` / `object` / `region` 四类选区的悬浮操作条",
                "`kind` / `actions` / `activeIds` / `compact` / `inline` / `disabled`；`@action`",
              ],
              [
                "`OfficeStatusBar`",
                "底部状态栏；显示页码、状态徽章、错误/警告读屏提示、视图切换和缩放控制",
                "`page` / `totalPages` / `status` / `leftItems` / `statusBadge` / `viewModes` / `zoom` / `isMobile`",
              ],
              [
                "`OfficeFindBar`",
                "通用查找替换栏；兼容中文输入法合成状态，支持大小写/全词/正则切换和 `aria-live` 播报",
                "`query` / `caseSensitive` / `wholeWord` / `regex` / `showReplace`；`@previous` / `@next` / `@close`",
              ],
            ],
          },
          {
            type: "p",
            text: "同时导出 `OfficeToolbar`、`OfficeToolbarGroup`、`OfficeToolbarSeparator`、`OfficePageControl`、`OfficeZoomControl`、`OfficeSearchPopover`、`OfficeEmptyState`、`OfficeErrorState`、`OfficeLoadingState`、`DocumentViewerSidebar`，以及基于 Reka UI 封装的基础组件：`OfficeButton`、`OfficeIconButton`、`OfficeInput`、`OfficeTextarea`、`OfficeSelect`、`OfficeDropdownMenu`、`OfficeContextMenu`、`OfficeDialog`、`OfficeSheet`、`OfficePopover`、`OfficeTooltip`、`OfficeTabs`、`OfficeToggle` 和 `OfficeToastProvider` / `useOfficeToast`。",
          },
        ],
      },
      {
        id: "block-code-examples",
        title: "接入示例",
        blocks: [
          {
            type: "code",
            lang: "vue",
            title: "FileSystem 四种视图与自定义 #preview 插槽",
            code: `<script setup lang="ts">
import { ref } from "vue"
import { FileSystem, type FileSystemItem, type FileSystemView } from "@arcships/vue-ui"
import "@arcships/vue-ui/style.css"
import "@arcships/vue-ui/theme.css"

const items = ref<FileSystemItem[]>([
  { id: "root-contracts", name: "合同归档", type: "folder", children: [] },
  { id: "doc-1", name: "年度报告.docx", type: "file", size: 248320 },
])
const currentView = ref<FileSystemView>("columns")
const selectedId = ref<string | null>(null)
</script>

<template>
  <div data-office-theme="light">
    <FileSystem
      v-model:view="currentView"
      v-model:selected-id="selectedId"
      :items="items"
      @open-file="(item) => console.log('打开文件:', item.name)"
    >
      <template #preview="{ item, url }">
        <div class="app-preview">
          <p>当前预览：{{ item.name }}</p>
          <a v-if="url" :href="url" target="_blank" rel="noreferrer">下载原文件</a>
        </div>
      </template>
    </FileSystem>
  </div>
</template>`,
          },
          {
            type: "code",
            lang: "ts",
            title: "SchemaBuilder 的导入、校验与导出",
            code: `import {
  parseJsonSchema,
  serializeSchemaBuilderSchema,
  validateSchemaBuilderSchema,
} from "@arcships/vue-ui"

// 把后端返回的 JSON Schema 转成编辑器数据
const schema = parseJsonSchema({
  type: "object",
  properties: {
    invoiceNo: { type: "string", description: "发票号码" },
    amount: { type: "number", description: "含税金额" },
  },
  required: ["invoiceNo"],
})

// 检查同级重名、空字段名和类型是否合法
const issues = validateSchemaBuilderSchema(schema)
if (issues.length === 0) {
  const jsonSchema = serializeSchemaBuilderSchema(schema)
  console.log(jsonSchema)
}`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "查看完整 Props / Events / Slots",
            text: "10 个业务 Block、共享工具栏、辅助 Composables 和 Reka 基础组件的完整签名见 [UI Blocks、Chrome 与主题 API](/#/docs/api-ui-blocks)。",
          },
          {
            type: "demo-card",
            title: "通用组件画廊",
            desc: "在线体验 CsvViewer、SignaturePad、ESignatureFields、BoundingBoxCitations、LayoutBlocks、DocumentSplits 和基础组件。",
            to: "/components",
            accent: "neutral",
            cta: "浏览组件画廊",
          },
          {
            type: "demo-card",
            title: "FileSystem 四视图工作台",
            desc: "体验 icons / list / columns / gallery 四种视图、筛选排序、键盘导航和 #preview 插槽。",
            to: "/file-system",
            accent: "neutral",
            cta: "打开 FileSystem 演示",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 4. theming-icons
  // =========================================================================
  {
    slug: "theming-icons",
    group: "通用 UI 与定制",
    title: "主题、Design Token 与图标体系",
    enTitle: "Theming, Design Tokens & Kubai Icons",
    description:
      "切换明暗主题和界面密度、覆盖五种格式主色、调整细边框（0.5px）及注册自定义图标。",
    accent: "neutral",
    packages: ["@arcships/vue-ui"],
    demoRoute: "/components",
    sections: [
      {
        id: "theme-density-attributes",
        title: "OfficeThemeProvider 与作用域属性",
        blocks: [
          {
            type: "p",
            text: "所有 CSS 变量都只在 `[data-office-theme]` 节点内部生效，不会影响你应用的全局主题类名、CSS Reset 或 Tailwind 配置。推荐用 `<OfficeThemeProvider>` 包住文档区域，也可以直接在容器元素上写对应的 `data-*` 属性。",
          },
          {
            type: "table",
            headers: ["属性 / Prop", "可选值", "说明"],
            rows: [
              [
                "`data-office-theme` / `theme`",
                "`\"light\" | \"dark\" | \"system\"`",
                "控制浅色/暗色；选 `system` 会跟随系统 `prefers-color-scheme`，并把实际值写入 `data-office-theme-resolved`",
              ],
              [
                "`data-office-density` / `density`",
                "`\"comfortable\" | \"compact\"`",
                "调整控件高度和间距（如 `--office-control-height`：`2.25rem` vs `2rem`），不改配色",
              ],
              [
                "`data-office-app` / `app`",
                "`\"docx\" | \"xlsx\" | \"pptx\" | \"pdf\" | \"ofd\" | \"system\"`",
                "切换 `--office-app-accent` / `--office-app-accent-soft` / `--office-app-accent-ring` 格式强调色",
              ],
              [
                "`data-office-reduce-motion` / `reduceMotion`",
                "`true | false`",
                "把动画时长设为 0，并关掉图标微动效",
              ],
            ],
          },
          {
            type: "code",
            lang: "vue",
            title: "使用 OfficeThemeProvider 和 useOfficeTheme()",
            code: `<script setup lang="ts">
import { ref } from "vue"
import { OfficeIcon, OfficeThemeProvider, useOfficeTheme } from "@arcships/vue-ui"

const theme = ref<"light" | "dark" | "system">("system")
const density = ref<"comfortable" | "compact">("comfortable")
const ctx = useOfficeTheme() // 只读响应式状态: theme / resolvedTheme / density / locale / isDark
</script>

<template>
  <OfficeThemeProvider :theme="theme" :density="density" app="docx" locale="zh-CN">
    <div class="office-surface">
      <OfficeIcon name="check" icon-style="line" />
      <span>当前生效主题：{{ ctx.resolvedTheme.value }}</span>
    </div>
  </OfficeThemeProvider>
</template>`,
          },
        ],
      },
      {
        id: "format-accents-hairlines",
        title: "五种格式主色与细边框（0.5px）变量",
        blocks: [
          {
            type: "p",
            text: "浅色和暗色模式下，五种格式的主色都满足 WCAG AA 对比度要求。工具栏、卡片、纸张、浮层和菜单统一用 `--office-hairline: 0.5px` 画细边框（0.5px）。",
          },
          {
            type: "table",
            headers: ["格式（`data-office-app`）", "浅色 `--office-app-accent`", "浅色软底 `--office-app-accent-soft`", "暗色 `--office-app-accent`"],
            rows: [
              ["DOCX（蓝）", "`#2463b8`", "`#e8f1fb`", "`#5b9cf0`"],
              ["XLSX / CSV（绿）", "`#2d7a47`", "`#e9f3ed`", "`#68bf86`"],
              ["PPTX（红橙）", "`#b82e1a`", "`#fbeae5`", "`#ee6a54`"],
              ["PDF（红）", "`#c82323`", "`#fdecec`", "`#f87171`"],
              ["OFD（印章红）", "`#b91c1c`", "`#fef2f2`", "`#f87171`"],
              ["System（默认蓝）", "`#2563eb`", "`#eff6ff`", "`#60a5fa`"],
            ],
          },
          {
            type: "table",
            headers: ["层级变量", "浅色", "暗色", "用途"],
            rows: [
              ["`--office-hairline`", "`0.5px`", "`0.5px`", "细边框（0.5px）和阴影环宽度"],
              ["`--office-chrome-bg`", "`#f5f5f5`", "`#18191b`", "顶栏 / Ribbon 背景色"],
              ["`--office-canvas`", "`#e9ebee`", "`#26282c`", "文档画布四周底色"],
              ["`--office-panel-bg`", "`#f8f9fa`", "`#1c1e21`", "导航栏 / 检查器背景色"],
              ["`--office-paper`", "`#ffffff`", "`#ffffff`", "纸张底色（固定为白色）"],
              ["`--office-shadow-card`", "`0 1px 4px rgb(0 0 0 / 5%), 0 0 0 0.5px rgb(0 0 0 / 9%)`", "`0 1px 4px rgb(0 0 0 / 35%), 0 0 0 0.5px rgb(255 255 255 / 11%)`", "悬浮卡片阴影和细边框"],
              ["`--office-shadow-paper`", "`0 4px 20px rgb(0 0 0 / 10%), 0 0 0 0.5px rgb(0 0 0 / 9%)`", "`0 8px 28px rgb(0 0 0 / 50%), 0 0 0 0.5px rgb(255 255 255 / 12%)`", "纸张阴影和细边框"],
            ],
          },
        ],
      },
      {
        id: "css-imports-overrides",
        title: "样式引入顺序与品牌覆盖",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-ui/theme.css` 已经包含了 `tokens.css` 和 `light` / `dark` / `system` 三套变量。如果只需要基础的浅色变量，也可以单独引入 `@arcships/vue-ui/tokens.css`。",
          },
          {
            type: "code",
            lang: "ts",
            title: "推荐引入顺序（main.ts）",
            code: `// 1. 先引入通用组件和按需使用的格式包样式
import "@arcships/vue-ui/style.css"
// 2. 再引入完整主题变量（已包含 tokens.css）
import "@arcships/vue-ui/theme.css"
// 3. 最后引入你自己的主题覆盖样式
import "./app-office-theme.css"`,
          },
          {
            type: "code",
            lang: "css",
            title: "修改字体、圆角和格式主色（app-office-theme.css）",
            code: `/* 只在 [data-office-theme] 内部覆盖 UI 字体和圆角 */
[data-office-theme] {
  --office-font-sans: "Inter", "Noto Sans SC", ui-sans-serif, system-ui, sans-serif;
  --office-font-mono: "JetBrains Mono", ui-monospace, monospace;
  --office-radius: 0.5rem;
}

/* 单独调整某个格式的主题强调色 */
[data-office-theme][data-office-app="docx"] {
  --office-app-accent: #1d4ed8;
  --office-app-accent-soft: #eff6ff;
}`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "统一 UI 字体",
            text: "覆盖 `--office-font-sans` 和 `--office-font-mono` 之后，所有工具栏、弹层和表单都会跟着你的应用换字体；文档正文不受影响，依然按原文件字体显示。",
          },
        ],
      },
      {
        id: "office-icon-guide",
        title: "<OfficeIcon> 风格与自定义图标注册",
        blocks: [
          {
            type: "p",
            text: "`<OfficeIcon />` 统一封装了 `kubai-icons-vue@0.35.2` 和 15 个内置办公图标（如 `border-all`、`column-insert`、`row-insert-above`、`merge-cells`、`split-cells`、`grid-off`）。支持 `line` / `duotone` / `layered` 三种风格，以及 `hover` / `click` 微动效（开启 `reduceMotion` 时自动关闭）。",
          },
          {
            type: "table",
            headers: ["`icon-style`", "视觉效果", "适合用在"],
            rows: [
              ["`\"line\"`（默认）", "线性描边（默认 `strokeWidth: 2`，可传 `1.65` 调细）", "工具栏按钮、菜单项、导航列表和状态图标"],
              ["`\"duotone\"`", "主线条加半透明底色", "空状态、提示框、表单分组标题"],
              ["`\"layered\"`", "多层着色效果", "文件类型标识、入口卡片、搜索分类"],
            ],
          },
          {
            type: "code",
            lang: "vue",
            title: "使用 <OfficeIcon> 并用 provideOfficeIcons() 注册自定义图标",
            code: `<script setup lang="ts">
import { OfficeIcon, provideOfficeIcons } from "@arcships/vue-ui"
import BrandSealIcon from "./BrandSealIcon.vue"

// 在父组件里注册后，子组件里直接按名字使用
provideOfficeIcons({
  "brand-seal": BrandSealIcon,
})
</script>

<template>
  <div class="icon-row">
    <OfficeIcon name="file-text" :size="18" icon-style="layered" trigger="hover" />
    <OfficeIcon name="merge-cells" :size="16" :stroke-width="1.65" />
    <OfficeIcon name="brand-seal" :size="18" />
    <!-- 也可以临时直接传图标组件 -->
    <OfficeIcon :icon="BrandSealIcon" :size="16" />
  </div>
</template>`,
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 5. packages
  // =========================================================================
  {
    slug: "packages",
    group: "标准与发布",
    title: "12 个公开包与导入路径",
    enTitle: "12 Public Packages & Exports Contract",
    description:
      "12 个公开包一览、50 条 exports 导入路径和 Vite / TS 配置建议。",
    accent: "neutral",
    packages: [
      "@arcships/office-interaction",
      "@arcships/office-agent",
      "@arcships/docx-core",
      "@arcships/xlsx-core",
      "@arcships/pptx-core",
      "@arcships/ofd-core",
      "@arcships/vue-docx",
      "@arcships/vue-xlsx",
      "@arcships/vue-pptx",
      "@arcships/vue-pdf",
      "@arcships/vue-ofd",
      "@arcships/vue-ui",
    ],
    sections: [
      {
        id: "packages-overview",
        title: "12 个公开包一览（v0.11.0）",
        blocks: [
          {
            type: "p",
            text: "12 个公开包统一使用版本号 `0.11.0`（Apache-2.0），按纯逻辑核心包、Agent 运行时和 Vue 3 组件包分开拆包，你需要什么装什么。XLSX 公式引擎和 5 步文件格式识别已经分别打包进 `@arcships/xlsx-core` 和 `@arcships/office-agent`，不用额外装。",
          },
          {
            type: "table",
            headers: ["包名", "版本", "做什么的", "常用导入路径"],
            rows: [
              ["`@arcships/office-interaction`", "`0.11.0`", "不依赖框架的跨格式引用接口、选择状态机、校验、序列化、图表几何和 Agent 会话类型", "`.`"],
              ["`@arcships/office-agent`", "`0.11.0`", "不带界面的浏览器/Node Agent 运行时、42 RPC / 27 MCP、LLM 多模态适配器和 6 种通信方式", "`.` / `./protocol` / `./transports`"],
              ["`@arcships/docx-core`", "`0.11.0`", "DOCX 解析、排版、导出 Worker、WASM、Agent 工具和 ODF 文本导入", "`./core` / `./runtime` / `./agent` / `./wasm-url` / `./worker`"],
              ["`@arcships/xlsx-core`", "`0.11.0`", "XLSX 数据模型、样式/图表/透视表/切片器、内置 WASM 公式引擎和 `.xlsm` 宏原样保留", "`./core` / `./runtime` / `./agent` / `./wasm-url` / `./worker`"],
              ["`@arcships/pptx-core`", "`0.11.0`", "PPTX 浏览器解析、播放/动画/转场引擎、可编辑 AST 和 22 个 Agent 工具", "`.` / `./browser` / `./editor`"],
              ["`@arcships/ofd-core`", "`0.11.0`", "纯 TS/浏览器 GB/T 33190-2016 OFD 和 GB/T 38540 电子印章解析、编辑、转 PDF 和 Agent 会话", "`.` / `./core` / `./agent`"],
              ["`@arcships/vue-docx`", "`0.11.0`", "Vue 3 `DocxViewer`、`DocxEditor`、`DocxDocumentSurface` 和 `useDocxAgentSession`", "`.` / `./style.css`"],
              ["`@arcships/vue-xlsx`", "`0.11.0`", "Vue 3 `XlsxViewer`、`XlsxSheetSurface`、`useXlsxAgentSession` 和按需拆出的图表/地图/WebGL 模块", "`.` / `./chart` / `./map` / `./webgl` / `./style.css`"],
              ["`@arcships/vue-pptx`", "`0.11.0`", "Vue 3 `PptxViewer`、`PptxEditor`、`PptxStage`、演讲者视图和 `usePptxAgentSession`", "`.` / `./style.css`"],
              ["`@arcships/vue-pdf`", "`0.11.0`", "Vue 3 `PdfViewer`、`PdfEditor`、`PdfSurface`、PDFium WASM 和不带界面的 Agent 会话", "`.` / `./headless` / `./assets/pdfium.wasm` / `./style.css`"],
              ["`@arcships/vue-ofd`", "`0.11.0`", "Vue 3 `OfdViewer`、`OfdEditor`、`OfdPageCanvas` 和 `useOfdAgentSession`", "`.` / `./style.css`"],
              ["`@arcships/vue-ui`", "`0.11.0`", "10 个业务 Block、Design System v2 工具栏框架、Reka 基础组件、主题变量和 `<OfficeIcon>`", "`.` / `./style.css` / `./tokens.css` / `./theme.css`"],
            ],
          },
        ],
      },
      {
        id: "exact-exports-map",
        title: "全部 50 条 exports 导入路径",
        blocks: [
          {
            type: "p",
            text: "下面列出的 50 条路径和各包 `package.json` 里的 `exports` 一一对应（包含 `./package.json`），都会按版本号规范保持稳定：",
          },
          {
            type: "table",
            headers: ["包名", "公开 `exports` 子路径"],
            rows: [
              ["`@arcships/office-interaction`", "`., ./package.json`"],
              ["`@arcships/office-agent`", "`., ./protocol, ./transports, ./package.json`"],
              ["`@arcships/docx-core`", "`., ./core, ./agent, ./runtime, ./wasm-url, ./assets/docx_wasm_bg.wasm, ./worker, ./export-worker, ./package.json`"],
              ["`@arcships/xlsx-core`", "`., ./core, ./agent, ./runtime, ./wasm-url, ./assets/duke_sheets_wasm_bg.wasm, ./worker, ./package.json`"],
              ["`@arcships/pptx-core`", "`., ./browser, ./editor, ./package.json`"],
              ["`@arcships/ofd-core`", "`., ./core, ./agent, ./package.json`"],
              ["`@arcships/vue-docx`", "`., ./style.css`"],
              ["`@arcships/vue-xlsx`", "`., ./chart, ./map, ./webgl, ./style.css`"],
              ["`@arcships/vue-pptx`", "`., ./style.css`"],
              ["`@arcships/vue-pdf`", "`., ./headless, ./assets/pdfium.wasm, ./style.css`"],
              ["`@arcships/vue-ofd`", "`., ./style.css`"],
              ["`@arcships/vue-ui`", "`., ./style.css, ./tokens.css, ./theme.css`"],
            ],
          },
        ],
      },
      {
        id: "bundler-setup",
        title: "Vite 与 TypeScript 配置建议",
        blocks: [
          {
            type: "code",
            lang: "ts",
            title: "通过公开路径加载包内的 Worker 和 WASM（Vite）",
            code: `import { createDocxRuntime } from "@arcships/docx-core/runtime"
import { bundledDocxWasmUrl } from "@arcships/docx-core/wasm-url"
import docxWorkerUrl from "@arcships/docx-core/worker?worker&url"

const runtime = createDocxRuntime({
  wasmUrl: bundledDocxWasmUrl,
  createWorker: () => new Worker(docxWorkerUrl, { type: "module" }),
})

// XLSX 同样提供了 @arcships/xlsx-core/wasm-url 和 @arcships/xlsx-core/worker
// PDF 纯逻辑会话直接从 @arcships/vue-pdf/headless 导入（不依赖 Vue）`,
          },
          {
            type: "code",
            lang: "ts",
            title: "在 vite.config.ts 里跳过 WASM 包的预打包",
            code: `import { defineConfig } from "vite"

export default defineConfig({
  optimizeDeps: {
    exclude: [
      "@arcships/docx-core",
      "@arcships/xlsx-core",
      "@arcships/vue-pdf",
    ],
  },
})`,
          },
          {
            type: "ul",
            items: [
              "**只用公开导入路径**：不要引用包内部文件，统一使用上表 `exports` 里的路径，这样在 Node.js ESM、Vite、Rspack、Webpack 5 和 Rollup 下都能正常解析。",
              "**TypeScript 配置**：把 `moduleResolution` 设为 `\"bundler\"` 或 `\"NodeNext\"`，子路径类型提示才会完整。",
              "**直接用包内的 WASM 和 Worker**：`bundledDocxWasmUrl`、`bundledXlsxWasmUrl` 配合 `?worker&url` 会自动生成带 hash 的产物地址，升级包时跟着更新。",
              "**图表/地图/WebGL 按需加载**：`@arcships/vue-xlsx` 的 `./chart`、`./map`、`./webgl` 用到哪个再引入哪个，不增加首屏体积。",
            ],
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 6. changelog-migration
  // =========================================================================
  {
    slug: "changelog-migration",
    group: "标准与发布",
    title: "更新日志与迁移指南",
    enTitle: "Changelog & Migration Guide",
    description:
      "v0.11.0 到 v0.8.0 的主要改动、升级步骤和 0.x 兼容说明。",
    accent: "neutral",
    sections: [
      {
        id: "release-history",
        title: "版本发布历史",
        blocks: [
          {
            type: "table",
            headers: ["版本", "发布日期", "公开包数", "主要改动"],
            rows: [
              [
                "`v0.11.0`",
                "2026-12-28",
                "12",
                "新增 `@arcships/office-agent`（42 RPC / 27 MCP / 6 种通信方式 / 多模态与四类脚本管理）；Design System v2 统一改用 Kubai Icons（移除 `@lucide/vue` 和 `@hugeicons/core-free-icons`）；新增 `OfficeRibbon` / `OfficeNavPane` / `OfficeInspectorPane` / `OfficeSelectionOverlay`；XLSX 大幅优化编辑（排序/筛选/透视汇总/插行列与图表修复）；DOCX 支持右键保选、CSS Custom Highlight、Teleport 主题修复与水平标尺；打磨 PPTX/PDF/OFD 交互",
              ],
              [
                "`v0.10.0`",
                "2026-12-26",
                "11",
                "新增 `@arcships/ofd-core` 和 `@arcships/vue-ofd`；5 步按文件内容识别支持 WPS/ET/DPS、旧版 OLE2、ODF、RTF、MHTML 和从 Apple iWork 提取预览 PDF；统一五种格式的 `OfficeEditableSession` Agent 会话；DOCX 重排后重新解析锚点，OFD 支持 CA 验签回调和可选 TTF PDF 嵌入",
              ],
              [
                "`v0.9.1`",
                "2026-12-03",
                "9",
                "把 `@arcships/duke-sheets-wasm` 改为内部私有包，产物直接并入 `@arcships/xlsx-core`；补齐 0.9.0 的全部 9 个公开包",
              ],
              [
                "`v0.9.0`",
                "2026-12-03",
                "9",
                "`/docx-editor` 默认改用 `inputSurface=\"mirror\"` 静态 DOM 容器加单个 inline textarea；XLSX 修复首字重复以及合并单元格的编辑和取消合并；PPTX 浏览模式支持播视频；PDF 支持搜索和表单 Fill/Design 切换；Blocks 默认不含外层演示框（加 `?demo=1` 显示）",
              ],
              [
                "`v0.8.1 / v0.8.0`",
                "2026-11-21",
                "9",
                "新增 `FileSystem`、`SchemaBuilder`、`CsvViewer` 和图表几何接口；对齐 Extend UI 变量、补齐 Reka 基础组件和共享工具栏，增强 WCAG AA 对比度并加上多视口视觉回归检查",
              ],
            ],
          },
        ],
      },
      {
        id: "upgrade-steps",
        title: "从 v0.9.x / v0.10.x 升级到 v0.11.0",
        blocks: [
          {
            type: "ol",
            items: [
              "把项目里已装的所有 `@arcships/*` 公开包一起升到 `0.11.0`，保持版本一致。",
              "如果 `package.json` 里以前单独装过 `@arcships/duke-sheets-wasm`，删掉它，统一从 `@arcships/xlsx-core` 导入类型和 WASM 入口。",
              "如果代码里以前配合 Office 组件直接引用了 `@lucide/vue` 或 `@hugeicons/core-free-icons`，改成 `<OfficeIcon name=\"...\" />`，自定义 SVG 用 `provideOfficeIcons()` 注册。",
              "检查入口文件，确保先引入 `@arcships/vue-ui/style.css` 再引入 `@arcships/vue-ui/theme.css`，并在外层容器加上 `data-office-theme`（需要的话再加 `data-office-app`）。",
              "要用统一的浏览器/Node Agent 运行时或 MCP 接口，新装 `@arcships/office-agent`；纯逻辑 PDF / OFD 会话直接从 `@arcships/vue-pdf/headless` 和 `@arcships/ofd-core/agent` 引入。",
              "如果构建脚本里写过包内部路径，对照 [12 个公开包与导入路径](/#/docs/packages) 改成正式的 `exports` 子路径。",
            ],
          },
          {
            type: "install",
            packages: [
              "@arcships/office-interaction@0.11.0",
              "@arcships/office-agent@0.11.0",
              "@arcships/vue-ui@0.11.0",
            ],
            title: "升级共享核心包到 v0.11.0",
          },
        ],
      },
      {
        id: "deprecation-policy",
        title: "已弃用接口的 0.x 兼容说明",
        blocks: [
          {
            type: "callout",
            variant: "info",
            title: "0.x 期间保持向后兼容",
            text: "所有标了 `@deprecated` 的公开接口（包括从 `0.2.0` 起就标出的旧入口），在整个 `0.x` 阶段都会继续保留，最早只会在 `1.0.0` 大版本里移除。",
          },
          {
            type: "ul",
            items: [
              "`HugeIcon` / `HugeIconData`（`@arcships/vue-ui`）：保留零依赖的 SVG 渲染实现兼容老代码；新代码请直接用 `<OfficeIcon name=\"...\" />`。",
              "DOCX 旧分页辅助函数（`reconcilePageCountCandidateToTargetCountByScalingHeight`、`mergeTrailingPagesToTargetCount`）：继续保留导出；新代码推荐使用测量驱动分页 `PaginationMeasurementLoop`。",
              "旧版全局 WASM 配置和根入口暴露的底层单组件：保留导出方便平滑升级；新项目推荐用高层组件（`DocxViewer` / `DocxEditor` 等）、实例级 Runtime（`create*Runtime`）和 `./core` 纯数据入口。",
              "每次大版本真正删除旧接口之前，发布说明里都会附上逐条替换示例。",
            ],
          },
        ],
      },
    ],
  },
]
