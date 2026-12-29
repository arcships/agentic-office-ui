# `@arcships/office-agent` 工具与协议 Schema 参考（v1.0.0-rc.1）

> **版本**：`v1.0.0-rc.1`（2026-12-29）
> **机器可读 Schema**：[`benchmarks/schemas/office-agent-tools.schema.json`](../../benchmarks/schemas/office-agent-tools.schema.json)
> **数据来源**：直接提取自已构建产物 `packages/{docx-core,xlsx-core,pptx-core,ofd-core,vue-pdf,office-agent}/dist/*` 及 `packages/office-agent/src/{transports/mcp.ts,batch-dsl.ts}`，共 **42 个 JSON-RPC 2.0 方法**（含 **27 个内置 MCP `office_*` 工具**）、**91 个分格式会话工具** 与 **20 个独立错误码**。
> **关联文档**：[渲染与协作操作规范](../standards/rendering-and-operations-standard.md) · [Office Agent v2 技术 RFC](../testing/office-agent-v2-multimodal-alignment-and-scripts-plan.md) · [公开 API 合同](public-api-contract.md)

---

## 1. 包导出、六大浏览器传输层与 MCP 资源

### 1.1 `packages/office-agent` 公开导出（`package.json#exports`）

| 子路径 | 入口文件 | 核心导出能力 |
| --- | --- | --- |
| `@arcships/office-agent` (`.`) | `./dist/index.js` | `createOfficeAgentRuntime`、`openOfficeSession`、`createOfficeAgentBridge`、`describeOfficeAgent`、`extractSessionContent`、`captureSessionPreview`、`encodeRgbaPng`、`runBatchScript`、`validateBatchScript`、`parseCanonicalHandle`、`formatCanonicalHandle`、`inspectDocumentCapabilities`、`listMedia`/`inspectMedia`/`extractMedia`/`replaceMedia`/`updateMediaPlayback`/`sampleMedia`/`readMedia`、`inspectTimeline`/`updateTimeline`、`listScripts`/`readScript`/`stripScripts`、`extractVbaSourcesFromProjectBin`、`querySession`/`getSessionItem`、`rawGet`/`rawSet`/`rawListParts`、`mutateSession`/`batchMutateSession`、`validateDocumentBytes`、`extractIWorkPreviewPdf`、LLM 适配器（OpenAI/Anthropic/Gemini）以及全部协议与传输层再导出 |
| `@arcships/office-agent/protocol` | `./dist/protocol.js` | `OFFICE_AGENT_RPC_METHODS`（42）、`OFFICE_AGENT_RPC_ERROR_CODES`（16）、`JSON_RPC_ERROR_CODES`（5）、`MAX_INLINE_TEXT_BASE64_CHARS`（`4096`）、`OfficeAgentError`、`isJsonRpcRequest`/`isJsonRpcResponse`、`createJsonRpcSuccess`/`createJsonRpcError`、`bytesToBase64`/`base64ToBytes` 与全部 TS 类型 |
| `@arcships/office-agent/transports` | `./dist/transports.js` | 6 种浏览器传输层连接器：`createMcpHandler`、`registerWebMcpTools`、`connectWebSocketBridge`、`attachMessagePortBridge`/`attachWindowMessageBridge`/`createMessagePortClient`、`attachBroadcastChannelBridge`/`createBroadcastChannelClient`、`mountGlobalBridge` |

### 1.2 六种浏览器传输层

| 传输层 | 核心导出 | 协议/运行机制 |
| --- | --- | --- |
| **1. MCP (`2025-03-26`)** | `createMcpHandler(bridge, options)` | 实现 `initialize`、`notifications/initialized`、`ping`、`tools/list`、`tools/call`、`resources/list`、`resources/read`；默认分隔符 `__`；`includeBuiltInTools: true` 时暴露全部 **27 个内置 `office_*` 工具** |
| **2. WebMCP** | `registerWebMcpTools(bridge, options)` | 对接浏览器 `navigator.modelContext`（`registerTool` / `provideContext`），监听会话生命周期自动同步与清理 |
| **3. WebSocket** | `connectWebSocketBridge(bridge, options)` | 支持与本地/远端代理双向 JSON-RPC 2.0 通信与重连状态机 |
| **4. `postMessage` / `MessagePort`** | `attachMessagePortBridge` / `attachWindowMessageBridge` / `createMessagePortClient` | 跨 iframe/Worker RPC，自动收集 `Transferable` 零拷贝传输二进制，严格校验 `origin`（越权返回 `UNAUTHORIZED`） |
| **5. `BroadcastChannel`** | `attachBroadcastChannelBridge` / `createBroadcastChannelClient` | 同源多标签页 Office 会话协作与事件广播 |
| **6. GlobalHandle** | `mountGlobalBridge` | 挂载受控全局调试/自动化桥接句柄（适用于浏览器 E2E 与宿主控制台） |

### 1.3 三个标准 MCP Session Resources

| Resource URI 模板 | MIME Type | 内容说明 |
| --- | --- | --- |
| `office://sessions/{sessionId}/summary` | `application/json` | 会话摘要元数据（`format`、`sourceFormat`、`defaultExportFormat`、`isConvertedFromLegacy`、`revision`、`isDirty`、`pendingProposalCount` 等） |
| `office://sessions/{sessionId}/state` | `application/json` | 实时可编辑状态与待审阅提案队列（等价 `office/getState`） |
| `office://sessions/{sessionId}/tools` | `application/json` | 当前会话暴露的分格式工具列表（等价 `office/listTools`） |

---

## 2. 寻址、双坐标、多模态与 LLM 适配器

### 2.1 `CanonicalHandle` 同构寻址语法（全部索引 0-based）

由 `parseCanonicalHandle()` / `formatCanonicalHandle()` / `isCanonicalHandle()` 构成无损双射：

| 格式 | 合法语法示例 | 解析字段 |
| --- | --- | --- |
| **DOCX 顶层节点** | `docx:n3` | `{ format: "docx", nodeIndex: 3 }` |
| **DOCX 表格单元格段落** | `docx:t0:r1:c2:p0` | `{ format: "docx", tableIndex: 0, rowIndex: 1, colIndex: 2, paragraphIndex: 0 }` |
| **XLSX / XLSM 单元格或范围** | `xlsx:Model!B2:B5`、`xlsx:'My Sheet'!A1:C3`、`xlsm:Data!B2` | `{ format: "xlsx" \| "xlsm", sheet, range }`（支持 `$` 绝对引用与单引号转义） |
| **PPTX 幻灯片元素** | `pptx:s0:el5` | `{ format: "pptx", slideIndex: 0, elementId: "5" }` |
| **PPTX 幻灯片媒体** | `pptx:s0:media:m1` | `{ format: "pptx", slideIndex: 0, mediaId: "m1" }` |
| **OFD 页面对象** | `ofd:p0:obj3` | `{ format: "ofd", pageIndex: 0, objectId: "3" }` |
| **PDF 页面批注** | `pdf:p0:annot2` | `{ format: "pdf", pageIndex: 0, annotIndex: 2 }` |

### 2.2 `DualCoordinates` 双坐标与 Set-of-Mark（`[#k]`）

`office/capturePreview` 在 `includeDualCoordinates: true` 时返回对象级 `DualCoordinates`，在 `annotateMarks: true` 时叠加 Set-of-Mark 编号标记（`[#k]`，`marks: MarkEntry[]`）：

```ts
interface BoxRect { x: number; y: number; width: number; height: number }
type NativeCoordinateUnit = "emu" | "mm" | "pt" | "twips"

interface DualCoordinates {
  pxBox: BoxRect                         // 匹配返回 PNG 宽高的渲染画布像素坐标
  normBox: BoxRect                       // 严格归一化至 [0, 1] 的比例坐标
  nativeBox: BoxRect & { unit: NativeCoordinateUnit } // 原生单位：PPTX=emu, OFD=mm, PDF=pt, DOCX=twips/pt
}

interface MarkEntry {
  markId: number                         // 与图像上 [#k] 标记一一对应的编号
  handle: string                         // 关联 CanonicalHandle
  label?: string
  dualCoordinates: DualCoordinates
}
```

### 2.3 带外多模态传输（`MAX_INLINE_TEXT_BASE64_CHARS = 4096`）与三家 LLM 适配器

- **带外规则**：工具结果若包含图片或音频字节（`image` / `audio`），`serializeMultimodalResult()` 会将其剥离为独立原生多模态块（`{ type: "image" | "audio", data, mimeType }`），同时通过 `stripLargeBase64FromValue()` 保证 JSON 文本块中内联 base64 字符串严格 **`<= 4096` 字符**，避免污染上下文窗口。
- **三家 LLM 适配器**（位于 `src/llm-adapters.ts`）：
  - **OpenAI**：`toOpenAITools()`、`toOpenAIToolResult()`（输出 `text` / `image_url` / `input_audio`）
  - **Anthropic**：`toAnthropicTools()`、`toAnthropicToolResult()`（输出 `text` / `image` / `audio` base64 source）
  - **Gemini**：`toGeminiTools()`（`functionDeclarations`）、`toGeminiToolResult()`
  - **统一分发**：`dispatchLlmToolCall(runtime, input)`（自动按 `<sessionId>__<tool>` 或唯一匹配解析目标会话）

---

## 3. 全部 42 个 JSON-RPC 2.0 方法（含 27 个内置 MCP `office_*` 工具）

> 说明：标记 **`✓`** 的 **27 个**方法在 `createMcpHandler(bridge, { includeBuiltInTools: true })` 时以 `office_<method>`（`/` 替换为 `_`）自动注册为内置 MCP 工具。

### 3.1 会话与事务生命周期（15 个方法）

| JSON-RPC 方法 | 内置 MCP 工具 | 用途 |
| --- | :---: | --- |
| `office/listSessions` | — | 列出全部已打开或已挂载的 Office 会话摘要 |
| `office/openSession` | — | 从字节/文件/URL 打开并自动识别格式，创建会话 |
| `office/closeSession` | — | 关闭并释放指定会话资源 |
| `office/getState` | — | 获取会话状态、修订号与待审阅提案队列 |
| `office/listTools` | — | 列出当前或指定会话的分格式工具定义 |
| `office/callTool` | — | 调用指定会话的分格式工具（支持 `mode`、`expectedRevision`） |
| `office/applyTransaction` | — | 原子提交一组工具调用事务 |
| `office/acceptProposal` | — | 接受单条 `review` 模式提案 |
| `office/rejectProposal` | — | 拒绝并回滚单条 `review` 模式提案 |
| `office/acceptAllProposals` | — | 接受当前会话全部待审阅提案 |
| `office/rejectAllProposals` | — | 拒绝并回滚全部待审阅提案 |
| `office/undo` | — | 撤销上一步已提交操作 |
| `office/redo` | — | 重做上一步已撤销操作 |
| `office/exportBytes` | — | 按默认或目标格式导出字节（保持未改 ZIP 部件 SHA-256 不变） |
| `office/exportOfdAsPdf` | — | 将 OFD 会话导出为标准 `%PDF-` 字节 |

### 3.2 文档创建、模板与内容提取（3 个方法）

| JSON-RPC 方法 | 内置 MCP 工具 | 用途 |
| --- | :---: | --- |
| `office/createDocument` | ✓ `office_createDocument` | 从结构化载荷（如 Markdown→DOCX、表格 Schema→XLSX、大纲→PPTX）新建文档 |
| `office/mergeTemplate` | ✓ `office_mergeTemplate` | 跨格式 `{{key}}` 模板合并（split-run 安全、表格行重复展开） |
| `office/extractContent` | ✓ `office_extractContent` | 按目标格式提取纯文本/Markdown/结构化内容 |

### 3.3 L1/L2 查询与结构动词（4 个方法）

| JSON-RPC 方法 | 内置 MCP 工具 | 用途 |
| --- | :---: | --- |
| `office/query` | ✓ `office_query` | L1 路径/CSS 选择器查询（如 `p:contains(text)`、`Summary!B2:B5`、`slide[N] shape`） |
| `office/get` | ✓ `office_get` | 按路径或 `CanonicalHandle` 读取单个对象 |
| `office/mutate` | ✓ `office_mutate` | L2 通用结构动词（`add` / `set` / `remove` / `move` / `swap` / `findReplace`） |
| `office/batch` | ✓ `office_batch` | 原子批量变更，任一步骤失败整体回滚 |

### 3.4 L3 原始 ZIP/XML 逃生舱（3 个方法）

| JSON-RPC 方法 | 内置 MCP 工具 | 用途 |
| --- | :---: | --- |
| `office/rawGet` | ✓ `office_rawGet` | 读取指定 ZIP 部件原始内容 |
| `office/rawSet` | ✓ `office_rawSet` | 写回指定 ZIP 部件（强制 XML 良构、路径穿越防护与 OFD 签章保护） |
| `office/rawListParts` | ✓ `office_rawListParts` | 枚举归档内全部部件路径与元信息 |

### 3.5 自检、视觉预览、自发现与能力声明（4 个方法）

| JSON-RPC 方法 | 内置 MCP 工具 | 用途 |
| --- | :---: | --- |
| `office/validate` | ✓ `office_validate` | 运行类型化规则校验并输出 `ValidationReport` |
| `office/capturePreview` | ✓ `office_capturePreview` | 截取真实 PNG 字节 + 对象包围盒（支持 `DualCoordinates` 与 `[#k]` 标注） |
| `office/describe` | ✓ `office_describe` | 返回运行时元信息、支持格式、动词、选择器与可选 `compact` 工具清单 |
| `office/getCapabilities` | ✓ `office_getCapabilities` | 声明当前文档的读写能力、媒体清单与保真警告码 |

### 3.6 v2 多模态媒体、时间轴与四类脚本治理（13 个方法）

| JSON-RPC 方法 | 内置 MCP 工具 | 用途 |
| --- | :---: | --- |
| `office/listMedia` | ✓ `office_listMedia` | 枚举文档内图片/音频/视频媒体资产 |
| `office/inspectMedia` | ✓ `office_inspectMedia` | 读取指定媒体元数据、播放参数与书签 |
| `office/extractMedia` | ✓ `office_extractMedia` | 提取媒体原始字节（大载荷走带外传输） |
| `office/replaceMedia` | ✓ `office_replaceMedia` | 替换指定媒体资源并保持其余部件不变 |
| `office/updateMediaPlayback` | ✓ `office_updateMediaPlayback` | 更新音视频自动播放、循环、音量、起止时间等属性 |
| `office/sampleMedia` | ✓ `office_sampleMedia` | 对音视频按帧 hook / ASR hook 采样 |
| `office/readMedia` | ✓ `office_readMedia` | 读取媒体内容块（`image` / `audio` 原生多模态） |
| `office/listScripts` | ✓ `office_listScripts` | 列出文档内 A/B/C 类脚本与声明式逻辑 |
| `office/readScript` | ✓ `office_readScript` | 只读检视 VBA 源码、PDF JS 或声明式字段指令 |
| `office/stripScripts` | ✓ `office_stripScripts` | 安全剥离 `vba` / `pdf_js` / `all_executable` 并降级 Content-Type |
| `office/inspectTimeline` | ✓ `office_inspectTimeline` | 检查 PPTX `<p:timing>` 动画与媒体时间轴 |
| `office/updateTimeline` | ✓ `office_updateTimeline` | 更新幻灯片动画与媒体播放时序 |
| `office/runBatchScript` | ✓ `office_runBatchScript` | 执行 D 类零 `eval` 声明式批处理 DSL v2.0（含预算与原子回滚） |

---

## 4. 全部 91 个分格式会话工具（实时提取）

> 以下 5 张表由脚本直接从已构建产物中提取生成：**DOCX 23 + XLSX 21 + PPTX 22 + OFD 10 + PDF 15 = 91**。

### DOCX (`@arcships/docx-core`)（23 个工具）

| 工具名 | R/W | 参数（`*` 必填） | 说明 |
| --- | :---: | --- | --- |
| `read_document_outline` | R | `includeTables`: `boolean`<br>`includeComments`: `boolean`<br>`includeFormFields`: `boolean`<br>`includeTrackedChanges`: `boolean` | Return a concise outline of the DOCX document: headings, paragraph summaries, tables, sections, comments, form fields, and tracked changes. |
| `read_paragraphs` | R | `nodeIndexes`: `any[]`<br>`startIndex`: `integer`<br>`count`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`includeRuns`: `boolean`<br>`includeStyles`: `boolean`<br>`includeTrackedChanges`: `boolean`<br>`includeComments`: `boolean` | Read paragraph text, styles, runs, tracked changes, and comments for selected paragraphs or a range. |
| `read_table` | R | `tableIndex`: `integer`<br>`nodeIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`startRow`: `integer`<br>`maxRows`: `integer`<br>`includeCellStyles`: `boolean` | Read rows and cell contents of a body table addressed by tableIndex, nodeIndex, sourceId, or DocxObjectLocator. |
| `replace_paragraph_text` | W | `nodeIndex`: `integer`<br>`paragraphIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`text`: `string`<br>`replacement`: `string`<br>`searchText`: `string`<br>`find`: `string`<br>`matchAll`: `boolean`<br>`mode`: `"review" \| "immediate"` | Replace full paragraph text or matching substrings. In "review" mode emits live OOXML w:del/w:ins tracked changes in memory. |
| `insert_paragraph` | W | `text*`: `string`<br>`index`: `integer`<br>`afterNodeIndex`: `integer`<br>`beforeNodeIndex`: `integer`<br>`afterParagraphIndex`: `integer`<br>`beforeParagraphIndex`: `integer`<br>`headingLevel`: `integer`<br>`styleId`: `string`<br>`align`: `"left" \| "center" \| "right" \| "justify" \| "both" \| "distribute" \| "start" \| "end"`<br>`bold`: `boolean`<br>`italic`: `boolean`<br>`mode`: `"review" \| "immediate"` | Insert a new paragraph at a specified body position. In "review" mode marks the inserted content with OOXML w:ins. |
| `delete_paragraph` | W | `nodeIndex`: `integer`<br>`paragraphIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`mode`: `"review" \| "immediate"` | Delete a top-level paragraph. In "review" mode wraps content in OOXML w:del and marks the paragraph mark deleted. |
| `format_text_range` | W | `nodeIndex`: `integer`<br>`paragraphIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`start`: `integer`<br>`end`: `integer`<br>`startOffset`: `integer`<br>`endOffset`: `integer`<br>`bold`: `boolean`<br>`italic`: `boolean`<br>`underline`: `boolean`<br>`strike`: `boolean`<br>`color`: `string`<br>`highlight`: `string`<br>`fontFamily`: `string`<br>`fontSizePt`: `number`<br>`link`: `string`<br>`align`: `"left" \| "center" \| "right" \| "justify" \| "both" \| "distribute" \| "start" \| "end"`<br>`headingLevel`: `integer`<br>`mode`: `"review" \| "immediate"` | Apply run and/or paragraph formatting to a character range in a paragraph. In "review" mode emits w:rPrChange / w:pPrChange. |
| `edit_table_cells` | W | `tableIndex`: `integer`<br>`nodeIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`cells*`: `any[]`<br>`mode`: `"review" \| "immediate"` | Edit one or more table cell texts. In "review" mode emits OOXML w:del/w:ins inside each edited cell paragraph. |
| `insert_table_row` | W | `tableIndex`: `integer`<br>`nodeIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`rowIndex`: `integer`<br>`position`: `"above" \| "below"`<br>`values`: `any[]`<br>`mode`: `"review" \| "immediate"` | Insert a row into a body table with optional initial cell values. In "review" mode wraps inserted cell text in OOXML w:ins. |
| `add_comment` | W | `nodeIndex`: `integer`<br>`paragraphIndex`: `integer`<br>`tableIndex`: `integer`<br>`rowIndex`: `integer`<br>`cellIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`start`: `integer`<br>`end`: `integer`<br>`text*`: `string`<br>`author`: `string`<br>`initials`: `string`<br>`date`: `string`<br>`parentId`: `integer` | Add a comment anchored to a paragraph or table cell text range (or reply to an existing comment via parentId). |
| `set_form_field` | W | `nodeIndex`: `integer`<br>`paragraphIndex`: `integer`<br>`tableIndex`: `integer`<br>`rowIndex`: `integer`<br>`cellIndex`: `integer`<br>`childIndex`: `integer`<br>`fieldTag`: `string`<br>`fieldName`: `string`<br>`fieldTitle`: `string`<br>`fieldId`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`value`: `string`<br>`checked`: `boolean`<br>`mode`: `"review" \| "immediate"` | Set value or checked state of a DOCX form field (text, date, dropdown, or checkbox), addressed by fieldTag/fieldName/fieldTitle/fieldId or location. |
| `merge_template` | W | `data*`: `object`<br>`includeHeadersFooters`: `boolean`<br>`removeEmptyRows`: `boolean`<br>`missingPolicy`: `"preserve" \| "empty"`<br>`mode`: `"review" \| "immediate"` | Substitute {{key}} placeholders (including split-run placeholders) and expand {{#items}}...{{/items}} table repeat rows while preserving untouched package parts byte-for-byte. |
| `set_page_setup` | W | `sectionIndex`: `integer`<br>`marginTopTwips`: `number`<br>`marginBottomTwips`: `number`<br>`marginLeftTwips`: `number`<br>`marginRightTwips`: `number`<br>`headerTwips`: `number`<br>`footerTwips`: `number`<br>`gutterTwips`: `number`<br>`pageWidthTwips`: `number`<br>`pageHeightTwips`: `number`<br>`orientation`: `"portrait" \| "landscape"`<br>`mode`: `"review" \| "immediate"` | Update page margins (twips), page size (twips), and/or orientation for a document section. |
| `set_header_footer` | W | `slot*`: `"header" \| "footer"`<br>`variant`: `"default" \| "first" \| "even"`<br>`text*`: `string`<br>`sectionIndex`: `integer`<br>`mode`: `"review" \| "immediate"` | Create or update a section header or footer part (default, first, or even variant). |
| `insert_section_break` | W | `afterNodeIndex*`: `integer`<br>`breakType`: `"nextPage" \| "continuous" \| "evenPage" \| "oddPage"`<br>`mode`: `"review" \| "immediate"` | Insert a section break after the specified top-level paragraph node index. |
| `reply_comment` | W | `parentId*`: `integer`<br>`text*`: `string`<br>`author`: `string`<br>`initials`: `string`<br>`date`: `string` | Reply to an existing comment thread identified by parentId. |
| `resolve_comment` | W | `commentId*`: `integer`<br>`resolved`: `boolean` | Resolve or reopen a comment thread identified by commentId. |
| `delete_comment` | W | `commentId*`: `integer` | Delete a comment (and its replies, if it is a thread root) along with its anchors. |
| `search_replace` | W | `find*`: `string`<br>`replacement*`: `string`<br>`matchCase`: `boolean`<br>`wholeWord`: `boolean`<br>`maxReplacements`: `integer`<br>`mode`: `"review" \| "immediate"` | Find and replace text across body paragraphs and table cells while preserving run formatting. |
| `set_paragraph_style` | W | `nodeIndex`: `integer`<br>`paragraphIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`headingLevel`: `integer`<br>`styleId`: `string`<br>`align`: `"left" \| "center" \| "right" \| "justify" \| "both" \| "distribute" \| "start" \| "end"`<br>`spaceBeforePt`: `number`<br>`spaceAfterPt`: `number`<br>`lineSpacing`: `number`<br>`mode`: `"review" \| "immediate"` | Update paragraph heading level, styleId, alignment, spacing before/after (pt), or line spacing multiplier. |
| `insert_table` | W | `rows*`: `any[]`<br>`index`: `integer`<br>`afterNodeIndex`: `integer`<br>`beforeNodeIndex`: `integer`<br>`headerRow`: `boolean`<br>`columnWidthsTwips`: `any[]`<br>`mode`: `"review" \| "immediate"` | Insert a new table into the document body at the specified position. |
| `delete_table_row` | W | `tableIndex`: `integer`<br>`nodeIndex`: `integer`<br>`sourceId`: `string`<br>`locator`: `object`<br>`rowIndex*`: `integer`<br>`mode`: `"review" \| "immediate"` | Delete a row from a body table addressed by tableIndex, nodeIndex, sourceId, or locator. |
| `move_node` | W | `fromIndex*`: `integer`<br>`toIndex*`: `integer`<br>`mode`: `"review" \| "immediate"` | Move a top-level body node (paragraph or table) from fromIndex to toIndex. |

### XLSX (`@arcships/xlsx-core`)（21 个工具）

| 工具名 | R/W | 参数（`*` 必填） | 说明 |
| --- | :---: | --- | --- |
| `read_workbook_summary` | R | `includeCharts`: `boolean`<br>`includeTables`: `boolean`<br>`includeNamedRanges`: `boolean` | Return a token-efficient summary of the workbook: sheet list, used dimensions, chart count/list, table list, named ranges, and pivot/slicer presence. |
| `read_range` | R | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range*`: `string`<br>`includeFormulas`: `boolean`<br>`includeNumberFormats`: `boolean`<br>`maxCells`: `integer` | Read values, formulas, formatted display text, and number formats for a cell range. |
| `write_cells` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`cells`: `{ cell: string; value?: any; formula?: string }[]`<br>`range`: `string`<br>`values`: `any[]` | Write values and/or formulas to specific cells or a 2D range matrix, immediately recalculating dependent formulas in memory. |
| `format_range` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range*`: `string`<br>`bold`: `boolean`<br>`italic`: `boolean`<br>`underline`: `"none" \| "single" \| "double" \| "singleAccounting" \| "doubleAccounting"`<br>`strikethrough`: `boolean`<br>`fontName`: `string`<br>`fontSize`: `number`<br>`fontColor`: `string`<br>`fillColor`: `string`<br>`borderColor`: `string`<br>`borderStyle`: `"none" \| "thin" \| "medium" \| "thick" \| "dashed" \| "dotted" \| "double"`<br>`borderPreset`: `"all" \| "outside" \| "left" \| "right" \| "top" \| "bottom" \| "none"`<br>`horizontalAlign`: `"general" \| "left" \| "center" \| "right" \| "fill" \| "justify" \| "centerContinuous" \| "distributed"`<br>`verticalAlign`: `"top" \| "center" \| "bottom" \| "justify" \| "distributed"`<br>`wrapText`: `boolean`<br>`numberFormat`: `string` | Apply font, color, fill, border, alignment, wrapText, and number format styling to a cell range. |
| `apply_conditional_heatmap` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range*`: `string`<br>`kind`: `"colorScale" \| "dataBar" \| "iconSet"`<br>`colors`: `any[]`<br>`iconSet`: `string`<br>`showValue`: `boolean`<br>`reverse`: `boolean`<br>`thresholds`: `any[]` | Add a conditional formatting rule (colorScale heatmap, dataBar, or iconSet) to a range. |
| `insert_or_update_chart` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`chartId`: `string`<br>`range`: `string`<br>`family`: `"bar" \| "line" \| "pie"`<br>`chartType`: `string`<br>`title`: `string`<br>`hasHeaderRow`: `boolean`<br>`hasHeaderColumn`: `boolean`<br>`bounds`: `{ left?: number; top?: number; width?: number; height?: number }` | Insert a new chart from a cell range or update an existing chart's type (including modern chartEx types), title, or anchor bounds. |
| `create_table` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range*`: `string`<br>`name`: `string`<br>`hasHeaders`: `boolean`<br>`styleName`: `string` | Create a structured Excel table (ListObject) over a cell range. |
| `set_data_validation` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range*`: `string`<br>`validationType*`: `"list" \| "whole" \| "decimal" \| "date" \| "textLength" \| "none"`<br>`listSource`: `string`<br>`operator`: `string`<br>`value1`: `string`<br>`value2`: `string`<br>`allowBlank`: `boolean`<br>`showDropdown`: `boolean`<br>`inputMessage`: `string`<br>`errorMessage`: `string` | Apply or clear a data validation rule on a cell range. |
| `set_freeze_panes` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`row`: `integer`<br>`col`: `integer` | Set or clear frozen rows and columns on a worksheet. |
| `add_comment` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`cell*`: `string`<br>`text*`: `string`<br>`author`: `string` | Add, update, or remove a comment on a worksheet cell. |
| `set_cell_image` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`cell*`: `string`<br>`imageId`: `string`<br>`dataUrl*`: `string`<br>`mimeType`: `string`<br>`mode`: `0 \| 1`<br>`description`: `string` | Insert or replace a WPS DISPIMG cell image. |
| `manage_sheets` | W | `op*`: `"add" \| "remove" \| "rename" \| "reorder" \| "set_visibility"`<br>`name`: `string`<br>`newName`: `string`<br>`sheetIndex`: `integer`<br>`toIndex`: `integer`<br>`visibility`: `"visible" \| "hidden" \| "veryHidden"` | Add, remove, rename, reorder, or change visibility of worksheets in the workbook. |
| `insert_delete_rows_cols` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`axis*`: `"row" \| "col"`<br>`op*`: `"insert" \| "delete"`<br>`index*`: `integer`<br>`count`: `integer` | Insert or delete rows or columns on a worksheet, shifting cells, authored objects, and cross-sheet formula references (expanding adjacent range ends like SUM(B2:B4) -> SUM(B2:B5) on insert). |
| `merge_cells` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range*`: `string`<br>`unmerge`: `boolean` | Merge or unmerge a rectangular cell range on a worksheet. |
| `set_named_range` | W | `name*`: `string`<br>`ref`: `string`<br>`remove`: `boolean`<br>`localSheetId`: `integer` | Create, update, or remove a workbook or sheet-scoped defined name (named range). |
| `manage_pivot_table` | W | `op*`: `"list" \| "refresh_all" \| "create" \| "delete"`<br>`sheet`: `string`<br>`sheetIndex`: `integer`<br>`sourceRange`: `string`<br>`destCell`: `string`<br>`name`: `string` | List, refresh all, create, or delete pivot tables in the workbook. |
| `set_hyperlink` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`cell*`: `string`<br>`target*`: `string`<br>`tooltip`: `string` | Create, update, or remove an external or internal ('#Sheet!A1') hyperlink on a cell. |
| `set_auto_filter` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`range`: `string`<br>`clear`: `boolean` | Apply or clear a worksheet AutoFilter range. |
| `set_column_row_size` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`axis*`: `"row" \| "col"`<br>`index*`: `integer`<br>`size`: `number`<br>`hidden`: `boolean` | Set row height (points) or column width (characters) and/or hidden flag on a worksheet row or column. |
| `set_sheet_protection` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`protected*`: `boolean`<br>`password`: `string`<br>`allowSelectLockedCells`: `boolean`<br>`allowSelectUnlockedCells`: `boolean` | Enable or disable worksheet protection with optional password and selection flags. |
| `set_page_setup` | W | `sheet`: `string`<br>`sheetIndex`: `integer`<br>`orientation`: `"portrait" \| "landscape"`<br>`paperSize`: `integer`<br>`fitToPage`: `boolean`<br>`fitToWidth`: `integer`<br>`fitToHeight`: `integer`<br>`scale`: `integer`<br>`pageMargins`: `object`<br>`printAreas`: `any[]` | Configure worksheet page orientation, paper size, scaling/fit-to-page, margins, and print areas. |

### PPTX (`@arcships/pptx-core`)（22 个工具）

| 工具名 | R/W | 参数（`*` 必填） | 说明 |
| --- | :---: | --- | --- |
| `read_deck_outline` | R | — | Read a compact outline of all slides, dimensions, and element summaries. |
| `read_slide` | R | `slideId`: `string`<br>`slideIndex`: `number` | Read full details of one slide by slideId or zero-based slideIndex. |
| `audit_layout` | R | `slideId`: `string` | Run typography and geometry layout checks (overflow, overlap, out-of-bounds, tiny font, empty title) with suggested fix boxes. |
| `add_slide` | W | `index`: `number`<br>`backgroundColor`: `string`<br>`speakerNotes`: `string` | Insert a new blank slide at the given index (or append to the end). |
| `delete_slide` | W | `slideId*`: `string` | Delete a slide by slideId. |
| `reorder_slides` | W | `fromIndex*`: `number`<br>`toIndex*`: `number` | Move a slide from fromIndex to toIndex. |
| `add_textbox` | W | `slideId`: `string`<br>`slideIndex`: `number`<br>`text*`: `string`<br>`box`: `{ x: number; y: number; width: number; height: number; rotation?: number }`<br>`x`: `number`<br>`y`: `number`<br>`cx`: `number`<br>`cy`: `number`<br>`width`: `number`<br>`height`: `number`<br>`fontSize`: `number`<br>`color`: `string`<br>`bold`: `boolean`<br>`align`: `"left" \| "center" \| "right" \| "justify"`<br>`role`: `string` | Add a textbox element to a slide (accepts slideId or slideIndex, and box or flat x/y/cx/cy/width/height). |
| `add_shape` | W | `slideId`: `string`<br>`slideIndex`: `number`<br>`preset`: `string`<br>`text`: `string`<br>`box`: `{ x: number; y: number; width: number; height: number; rotation?: number }`<br>`x`: `number`<br>`y`: `number`<br>`cx`: `number`<br>`cy`: `number`<br>`width`: `number`<br>`height`: `number`<br>`style`: `object`<br>`role`: `string` | Add a geometric shape or connector to a slide (accepts slideId or slideIndex, and box or flat x/y/cx/cy/width/height). |
| `add_table` | W | `slideId`: `string`<br>`slideIndex`: `number`<br>`box`: `{ x: number; y: number; width: number; height: number; rotation?: number }`<br>`x`: `number`<br>`y`: `number`<br>`cx`: `number`<br>`cy`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rows*`: `any[]`<br>`headerRow`: `boolean` | Add a table element with rows and columns to a slide. |
| `update_element_text` | W | `elementId`: `string`<br>`shapeId`: `string \| number`<br>`slideId`: `string`<br>`slideIndex`: `number`<br>`text*`: `string` | Update the text content of a textbox or shape. |
| `update_element_geometry` | W | `elementId`: `string`<br>`shapeId`: `string \| number`<br>`slideId`: `string`<br>`slideIndex`: `number`<br>`box`: `object`<br>`x`: `number`<br>`y`: `number`<br>`cx`: `number`<br>`cy`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rotation`: `number` | Update position, size, or rotation of an element (accepts elementId or shapeId, and box or flat x/y/cx/cy/width/height). |
| `update_element_style` | W | `elementId`: `string`<br>`shapeId`: `string \| number`<br>`slideId`: `string`<br>`slideIndex`: `number`<br>`style*`: `object` | Update fill, stroke, typography, or alignment styles of an element. |
| `update_table_cell` | W | `elementId`: `string`<br>`shapeId`: `string \| number`<br>`slideId`: `string`<br>`slideIndex`: `number`<br>`row*`: `number`<br>`col*`: `number`<br>`text`: `string`<br>`cell`: `object` | Update text or style of a single table cell (auto-selects first table on slideIndex when elementId is omitted). |
| `update_chart_data` | W | `elementId*`: `string`<br>`data*`: `object` | Update categories, series, title, or chart kind on a chart element. |
| `delete_element` | W | `elementId*`: `string` | Delete an element from its slide. |
| `run_layout_script` | W | `slideId*`: `string`<br>`script*`: `string` | Run a safe, sandboxed (zero-eval) layout script against one slide using layout primitives. |
| `land_generated_pages` | W | `pages*`: `any[]`<br>`insertIndex`: `number` | Create one or more complete slides from structured page specs (streaming page-by-page generation). |
| `update_speaker_notes` | W | `slideId`: `string`<br>`slideIndex`: `number`<br>`text`: `string`<br>`notes`: `string` | Update or create speaker notes for a slide without modifying slide XML bytes. |
| `add_image` | W | `slideId`: `string`<br>`slideIndex`: `number`<br>`dataUrl`: `string`<br>`base64`: `string`<br>`mimeType`: `string`<br>`box`: `{ x: number; y: number; width: number; height: number; rotation?: number }`<br>`x`: `number`<br>`y`: `number`<br>`cx`: `number`<br>`cy`: `number`<br>`width`: `number`<br>`height`: `number`<br>`altText`: `string` | Embed an image (dataUrl or base64) onto a slide at EMU coordinates. |
| `duplicate_slide` | W | `slideId`: `string`<br>`slideIndex`: `number`<br>`insertAtIndex`: `number`<br>`insertIndex`: `number` | Duplicate an existing slide and insert the copy at insertAtIndex (defaults right after the source slide). |
| `merge_template` | W | `data*`: `object` | Replace {{key}} placeholders (including split across text runs) in slide shapes, tables, and speaker notes, leaving untouched slides byte-identical. |
| `search_replace_deck` | W | `find*`: `string`<br>`replacement*`: `string`<br>`matchCase`: `boolean`<br>`slideIndex`: `number`<br>`slideId`: `string` | Find and replace text across shapes, tables, and speaker notes (split-run safe), optionally scoped to one slide. |

### OFD (`@arcships/ofd-core`)（10 个工具）

| 工具名 | R/W | 参数（`*` 必填） | 说明 |
| --- | :---: | --- | --- |
| `read_ofd_outline_and_tags` | R | — | Read document outlines, custom XML tags (e.g. e-invoice fields), attachments, and electronic seals metadata. |
| `read_ofd_page_text` | R | `pageIndex*`: `integer` | Read extracted text lines and TextObject IDs/boundaries from an OFD page. |
| `verify_ofd_seals` | R | — | Inspect and structurally verify all electronic seals in the OFD document, reporting seal count, statuses/levels, and signed page references. |
| `highlight_ofd_region` | W | `pageIndex*`: `integer`<br>`x`: `number`<br>`y`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rectMm`: `{ x?: number; y?: number; width?: number; height?: number }`<br>`color`: `string`<br>`remark`: `string` | Add a non-destructive Highlight annotation over a millimeter region (flat x/y/width/height or nested rectMm) without modifying signed pages. |
| `add_ofd_comment` | W | `pageIndex*`: `integer`<br>`x`: `number`<br>`y`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rectMm`: `{ x?: number; y?: number; width?: number; height?: number }`<br>`remark`: `string`<br>`content`: `string`<br>`creator`: `string` | Add a Comment annotation note on an OFD page without modifying signed pages (accepts flat x/y/width/height + remark OR rectMm + content). |
| `insert_ofd_freetext` | W | `pageIndex*`: `integer`<br>`x`: `number`<br>`y`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rectMm`: `{ x?: number; y?: number; width?: number; height?: number }`<br>`text*`: `string`<br>`color`: `string` | Insert a FreeText annotation box on an OFD page. |
| `place_ofd_stamp` | W | `pageIndex*`: `integer`<br>`x`: `number`<br>`y`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rectMm`: `{ x?: number; y?: number; width?: number; height?: number }`<br>`dataUrl*`: `string`<br>`remark`: `string` | Place a raster stamp annotation image (data URL) on an OFD page. |
| `redact_ofd_region` | W | `pageIndex*`: `integer`<br>`x`: `number`<br>`y`: `number`<br>`width`: `number`<br>`height`: `number`<br>`rectMm`: `{ x?: number; y?: number; width?: number; height?: number }`<br>`remark`: `string` | Mark a region for opaque black redaction (flat x/y/width/height or nested rectMm). Blocked with POLICY_DENIED on sealed documents. |
| `replace_ofd_text_object` | W | `pageIndex*`: `integer`<br>`objectId`: `string \| number`<br>`textObjectId`: `string \| number`<br>`newText`: `string`<br>`find`: `string`<br>`replacement`: `string` | Replace text inside a TextObject by ID (objectId / textObjectId + newText) or find/replacement on a page. Blocked with POLICY_DENIED when electronic seals are present (signs.length > 0). |
| `merge_ofd_template` | W | `data*`: `object` | Replace {{key}} placeholders inside unsigned OFD TextObjects while preserving OFD.xml and PublicRes.xml SHA-256. Blocked with POLICY_DENIED on sealed documents. |

### PDF (`@arcships/vue-pdf`)（15 个工具）

| 工具名 | R/W | 参数（`*` 必填） | 说明 |
| --- | :---: | --- | --- |
| `read_pdf_outline` | R | — | Read the document bookmark/outline tree. |
| `read_page_text` | R | `pageIndex*`: `number` | Extract positioned text content for a single 0-based page index. |
| `list_annotations` | R | `pageIndex`: `number` | List annotations (excluding form widgets) on one page or across the entire document. |
| `list_form_fields` | R | `pageIndex`: `number` | List AcroForm fields (widgets) on one page or across the entire document. |
| `highlight_text_range` | W | `pageIndex*`: `number`<br>`charIndex`: `number`<br>`charCount`: `number`<br>`rects`: `any[]`<br>`color`: `string`<br>`contents`: `string`<br>`opacity`: `number` | Highlight a text character range or explicit canonical rectangles on a page. |
| `add_review_comment` | W | `pageIndex*`: `number`<br>`x`: `number`<br>`y`: `number`<br>`rect`: `object`<br>`contents`: `string`<br>`content`: `string`<br>`color`: `string` | Place a sticky note / review comment annotation at a canonical point (x, y) or rectangle (rect) on a page. Accepts contents or content. |
| `insert_free_text` | W | `pageIndex*`: `number`<br>`rect*`: `object`<br>`contents*`: `string`<br>`fontSize`: `number`<br>`fontColor`: `string`<br>`backgroundColor`: `string` | Insert a visible FreeText annotation box onto a page. |
| `add_shape_annotation` | W | `pageIndex*`: `number`<br>`shape*`: `string`<br>`rect`: `object`<br>`start`: `object`<br>`end`: `object`<br>`strokeColor`: `string`<br>`fillColor`: `string`<br>`strokeWidth`: `number`<br>`contents`: `string` | Add a square, circle, line, or arrow shape annotation onto a page. |
| `fill_form_fields` | W | `fields*`: `any[]` | Fill one or more AcroForm fields by field name or annotation ID. |
| `mark_redaction` | W | `pageIndex*`: `number`<br>`rect`: `object`<br>`rects`: `any[]`<br>`charIndex`: `number`<br>`charCount`: `number`<br>`overlayText`: `string`<br>`content`: `string`<br>`contents`: `string`<br>`color`: `string` | Mark a text range or rectangle for redaction (reversible until apply_redactions runs). |
| `apply_redactions` | W | `pageIndex`: `number` | Permanently apply pending redaction annotations on one page or across the document. |
| `read_page_labels` | R | — | Read the PDF /PageLabels display labels for every page in the document. |
| `check_pdf_signatures` | R | — | Inspect digital signature presence (/ByteRange), signature form fields, and page content signatures. |
| `list_links` | R | `pageIndex`: `number` | Extract link annotations (URI and internal destination links) and outline/bookmark links across one page or the whole document. |
| `extract_pages` | R | `pageIndexes*`: `any[]` | Extract a subset of 0-based pageIndexes into a new standalone PDF byte array and base64 payload. |

---

## 5. 四类脚本治理与零 `eval` Batch DSL v2.0

### 5.1 四类内嵌脚本与宏分类（`src/script-ops.ts`）

| 类别 | 定义 | 代表载体 | 治理动作 |
| --- | --- | --- | --- |
| **Class A** | 声明式/可求值逻辑 | DOCX 域代码（`<w:instrText>`/`<w:fldSimple>`）、Power Query M、XLSX/XLSM 公式、PPTX `<p:timing>` | `listScripts` / `readScript`（只读检视） |
| **Class B** | 内嵌明文可执行脚本 | PDF AcroForm JavaScript（`/Names/JavaScript`、`/AA`、`/OpenAction`、`/JS`） | `listScripts` / `readScript`（绝不执行）；`stripScripts("pdf_js" \| "all_executable")` |
| **Class C** | 二进制宏与原生组件 | `vbaProject.bin`（CFBF）、ActiveX、OLE 嵌入对象 | `readScript` 纯 TS 解压检视（`decompressMsOvba`）；导出默认透传；`stripScripts("vba" \| "all_executable")` 剥离并降级无宏 Content-Type |
| **Class D** | Agent 驱动声明式批处理 | `office/runBatchScript` JSON DSL v2.0 | 严禁 `eval` / `new Function`；白名单操作 + 预算 + 原子快照回滚 |

### 5.2 零 `eval` `office/runBatchScript` DSL v2.0 Schema（`src/batch-dsl.ts`）

```ts
interface BatchDslScript {
  version: "2.0"
  budget: {
    maxSteps: number   // 必填正整数，steps.length > maxSteps 触发 BATCH_BUDGET_EXCEEDED
    maxMs: number      // 必填正有限数，超时立即中止并原子回滚
  }
  mode: "review" | "immediate" // review 返回干跑 proposals；immediate 先拍 snapshot，失败/超时自动 restore
  steps: Array<{
    id: string         // 非空唯一标识
    op: BatchDslOp     // 必须属于下方 15 个白名单操作之一
    [key: string]: unknown
  }>
}
```

- **15 个白名单 `BATCH_DSL_ALLOWED_OPS`**：`listScripts`、`readScript`、`listMedia`、`inspectMedia`、`extractMedia`、`replaceMedia`、`updateMediaPlayback`、`sampleMedia`、`inspectTimeline`、`updateTimeline`、`query`、`get`、`mutate`、`stripScripts`、`getCapabilities`。
- **禁用键递归守卫（`ZERO_EVAL_VIOLATION`）**：任意层级出现 `eval`、`js`、`code`、`javascript`、`function`、`newfunction`、`__proto__`、`constructor`、`prototype`（大小写不敏感）立即拒绝并抛出 `POLICY_DENIED`（`data.code = "ZERO_EVAL_VIOLATION"`）。

---

## 6. 完整错误码表（20 个独立错误码）

> `JSON_RPC_ERROR_CODES` 定义 **5** 个标准码，`OFFICE_AGENT_RPC_ERROR_CODES` 定义 **16** 个业务/v2 码；其中 **`INVALID_PARAMS`** 在两侧均映射为 **`-32602`**，因此合计 **20 个独立错误码**。

| 错误码 | 名称 | 来源常量 | 触发场景 |
| :---: | --- | --- | --- |
| `-32700` | `PARSE_ERROR` | `JSON_RPC_ERROR_CODES` | JSON 报文解析失败 |
| `-32600` | `INVALID_REQUEST` | `JSON_RPC_ERROR_CODES` | 非法 JSON-RPC 2.0 请求结构 |
| `-32601` | `METHOD_NOT_FOUND` | `JSON_RPC_ERROR_CODES` | 未知 RPC/MCP 方法名 |
| `-32602` | `INVALID_PARAMS` | 两者共用 | 缺失必填参数、非法 base64、不支持的 URI、非法 DSL 版本/预算等 |
| `-32603` | `INTERNAL_ERROR` | `JSON_RPC_ERROR_CODES` | 未分类内部异常 |
| `-32001` | `REVISION_CONFLICT` | `OFFICE_AGENT_RPC_ERROR_CODES` | `expectedRevision` 乐观锁失配（零变更拒绝） |
| `-32002` | `SESSION_NOT_FOUND` | `OFFICE_AGENT_RPC_ERROR_CODES` | 目标 `sessionId` 不存在或无法唯一推断 |
| `-32003` | `SESSION_DISPOSED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 会话已关闭/销毁 |
| `-32004` | `POLICY_DENIED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 只读策略、工具黑白名单、OFD 签章保护、ZIP 路径穿越、`onBeforeMutate` 拒绝 |
| `-32005` | `FORMAT_UNSUPPORTED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 当前格式不支持该操作或导出目标 |
| `-32006` | `TOOL_FAILED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 分格式工具执行抛出异常 |
| `-32007` | `ABORTED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 调用被 `AbortSignal` 中断 |
| `-32008` | `UNAUTHORIZED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 未授权源站或凭据校验失败（如非法 `postMessage` origin） |
| `-32009` | `SESSION_LIMIT_EXCEEDED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 超出运行时最大并发会话限制 |
| `-32010` | `VALIDATION_FAILED` | `OFFICE_AGENT_RPC_ERROR_CODES` | XML 良构检查失败或文档结构验证不通过 |
| `-32011` | `MEDIA_NOT_FOUND` | `OFFICE_AGENT_RPC_ERROR_CODES` | 目标媒体资源不存在 |
| `-32012` | `MEDIA_TOO_LARGE` | `OFFICE_AGENT_RPC_ERROR_CODES` | 媒体载荷超过内联/提取阈值 |
| `-32013` | `SCRIPT_NOT_FOUND` | `OFFICE_AGENT_RPC_ERROR_CODES` | 目标脚本或 VBA 项目不存在 |
| `-32014` | `ZERO_EVAL_VIOLATION` | `OFFICE_AGENT_RPC_ERROR_CODES` | 批处理 DSL 触发非白名单 `op` 或禁用键守卫 |
| `-32015` | `BATCH_BUDGET_EXCEEDED` | `OFFICE_AGENT_RPC_ERROR_CODES` | 批处理步数超过 `maxSteps` 或耗时超过 `maxMs`（触发回滚） |
