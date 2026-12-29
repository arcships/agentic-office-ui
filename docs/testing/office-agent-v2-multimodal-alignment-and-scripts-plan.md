# Agentic Office UI v2 技术 RFC：多模态对齐、音视频生命周期与嵌入脚本治理

> 状态：**Proposed (Stage 4A — RFC & 冻结基准)** · 适用范围：`@arcships/office-agent` 与各格式核心包（DOCX / XLSX / XLSM / PPTX / OFD / PDF）
>
> 配套基准：`tests/editing-benchmark-corpus-v2/`（`manifest.json` / `capabilities.json` / `tasks.json`）· 生成脚本：`scripts/fixtures/generate-editing-benchmark-corpus-v2.mjs`

---

## 0. 背景与目标 (Context & Goals)

v1 基准建立了 `C × M × P` 自动化编辑评估体系，验证了生命周期、三层编辑、校验与传输能力。但在真实多模态 Agent 闭环中，仍存在四类结构性缺口：

1. **读-写寻址漂移 (Addressing Drift)**：0-based 与 1-based 混用、顶层段落与表格单元格 `<w:p>` 计数不一致，导致 Agent “看见的坐标”与“改写的目标”错位。
2. **多模态负载膨胀 (Inline Base64 Bloat)**：预览 PNG、内嵌图像/音频以 JSON 文本字段返回，未走 MCP / OpenAI / Anthropic / Gemini 原生多模态内容块（content blocks），也缺乏 Set-of-Mark (`[#k]`) 与区域放大 (`region`)。
3. **音视频黑盒 (A/V Blind Spot)**：PPTX/DOCX 内的 `.webm` / `.wav` / poster / WebVTT 字幕缺少无损提取、非破坏性播放控制（trim/fade/autoplay/loop/volume）、原地替换与时间轴读写接口。
4. **脚本与宏无治理 (Script & Macro Governance Gap)**：`.xlsm` 导出为 `.xlsx` 时静默丢失 `vbaProject.bin`；PDF AcroForm JavaScript、Power Query M 与 DOCX 域代码缺少分类审计、只读提取、显式剥离与零 `eval` 批量自动化 DSL。

v2 RFC 定义六条核心设计原则、对 v1 代码的诚实审计、竞品取舍矩阵、精确 TypeScript/RPC 契约与 `C2 × M2 × P2` 验收门槛。

---

## 1. 六大核心设计原则 (6 Core Design Principles)

### 1.1 读-写同构：`CanonicalHandle` 统一寻址

所有读取、预览标注、媒体引用、脚本归属与修改操作统一使用同一套确定性句柄 grammar，彻底消除 **0-based vs 1-based** 以及 **顶层 `<w:p>` vs 表格内 `<w:p>`** 漂移：

| 格式 | CanonicalHandle 示例 | 语义说明 |
|---|---|---|
| DOCX 顶层节点 | `docx:n3` | `<w:body>` 直接子节点第 3 项（0-based；含段落与表格，绝不混入表格内部 `<w:p>`） |
| DOCX 表格单元格段落 | `docx:t0:r1:c2:p0` | 第 0 个顶层表格 → 第 1 行 → 第 2 列 → 第 0 个段落（全部 0-based） |
| XLSX / XLSM 区域 | `xlsx:Summary!B2:B5` | 工作表名（含空格/特殊字符时单引号转义）+ A1 单元格或区域 |
| PPTX 幻灯片元素 | `pptx:s0:el3` | 第 0 页幻灯片（0-based）→ `spTree` 元素 / `cNvPr id` 对应对象 |
| PPTX 媒体对象 | `pptx:s0:media:m1` | 第 0 页幻灯片内第 1 个媒体资源（video/audio/poster/caption） |
| OFD 页面对象 | `ofd:p0:obj3` | 第 0 页（0-based）→ 对象 ID 3 |
| PDF 页面批注/控件 | `pdf:p0:annot2` | 第 0 页（0-based）→ `/Annots` 数组中第 2 项 |

**约束**：`parseCanonicalHandle(raw)` 与 `formatCanonicalHandle(parsed)` 必须构成无损双射；`office/query`、`office/get`、`office/mutate`、`office/capturePreview`、`office/listMedia`、`office/listScripts` 必须输出并接受同一 `handle`。

### 1.2 双坐标契约 (`DualCoordinates`)

所有视觉框（`PreviewBox`、Set-of-Mark `MarkEntry`、OCR/版面命中框）同时返回三套坐标，避免像素分辨率缩放或跨 DPI 换算误差：

```ts
export interface BoxRect {
  x: number
  y: number
  width: number
  height: number
}

export type NativeCoordinateUnit = "emu" | "mm" | "pt" | "twips"

export interface NativeBox extends BoxRect {
  unit: NativeCoordinateUnit
}

export interface DualCoordinates {
  /** 渲染画布像素坐标（与返回 PNG 的 width/height 严格一致） */
  pxBox: BoxRect
  /** 归一化坐标，所有分量严格位于 [0, 1] */
  normBox: BoxRect
  /** 文档格式原生坐标（PPTX=emu, OFD=mm, PDF=pt, DOCX=twips/pt） */
  nativeBox: NativeBox
}
```

校验不变量：`normBox.x ≈ pxBox.x / imgWidth`（误差 `≤ 1e-3`），`0 ≤ x, y, width, height ≤ 1`。

### 1.3 带外多模态与原生内容块 (Out-of-Band Multimodal & Native Content Blocks)

- **禁止**在任何 JSON `{ type: "text" }` 返回体中内联大段原始 PNG / WAV / WebM base64（门禁阈值：`maxTextBase64Chars <= 4096`）。
- 常规结构化读取（`read_*`、`office/query`、`office/extractContent`）仅返回轻量媒体占位符（`{ kind: "media_ref", handle, part, mimeType, byteLength, durationMs?, posterHandle? }`）。
- `office/capturePreview`、`office/readMedia`、`office/sampleMedia` 在 MCP 与三大 LLM 适配器上必须输出**原生多模态内容块**：
  - MCP：`{ type: "image", data, mimeType }` / `{ type: "audio", data, mimeType }`，元数据走 `structuredContent` 或短文本摘要。
  - OpenAI：`toOpenAIToolResult(...)` → `{ type: "image_url" }` / `{ type: "input_audio" }` 语义块。
  - Anthropic：`toAnthropicToolResult(...)` → `{ type: "image", source: { type: "base64", media_type, data } }`。
  - Gemini：`toGeminiToolResult(...)` → `{ inlineData: { mimeType, data } }`。
- **Set-of-Mark (`annotateMarks: true`)**：在预览图上叠加 `[#k]` 编号框，并返回 `marks: [{ markId: k, handle, label?, dualCoordinates }]`，让视觉模型直接以 `[#k]` 反查精确 `CanonicalHandle`。
- **区域裁剪放大 (`region`)**：支持归一化 `{ x, y, width, height }` 子区域裁剪输出高清局部 PNG（`maxDimension` 限幅）。

### 1.4 音视频生命周期 (`Inspect → Sample → Extract → External Tool → Replace`)

重型编解码/转码严格解耦到外部工具（如 ffmpeg）或可选宿主注入的 `mediaProcessor` hook，核心包保持纯 TypeScript、零原生依赖：

1. **Inspect**：`office/listMedia` / `office/inspectMedia` 盘点嵌入的 video/audio/image/caption 部件、MIME、字节数、SHA-256、绑定 `handle` 与现有 trim/volume/bookmark 元数据。
2. **Sample**：`office/sampleMedia` 提取字幕（WebVTT cues）、关键帧（依赖浏览器 hook 或可选 `mediaProcessor`）及可选 ASR hook 文本。
3. **Extract**：`office/extractMedia` 无损导出原始字节（优先零拷贝 `Transferable ArrayBuffer` / `Uint8Array`，供外部工具消费或独立 `.mp4`/`.webm`/`.wav` 下载）。
4. **Non-destructive Playback Update**：`office/updateMediaPlayback` 仅改写 OOXML `<p14:media>` / `<p14:trim>` / `<p:cMediaNode>` / poster / WebVTT 引用，不触碰底层音视频二进制字节。支持字段：`trimStartMs`、`trimEndMs`、`fadeInMs`、`fadeOutMs`、`autoplay`、`loop`、`muted`、`volume`、`poster`、`captions`。
5. **Lossless In-Place Replace**：`office/replaceMedia` 原地替换指定媒体部件，100% 保留原有动画时间轴、布局及未触碰幻灯片（如 `slide3.xml`）的 SHA-256。

### 1.5 四类嵌入脚本与宏治理 (4-Class Script & Macro Governance)

| 类别 | 范围与示例 | 默认策略 | 安全边界 |
|---|---|---|---|
| **Class A（声明式/可求值）** | Excel 公式（含 `LAMBDA`/`LET`）、Power Query M（`customXml`）、PPTX `<p:timing>`、DOCX 域代码（`MERGEFIELD`/`IF`/`DATE`/`TOC`） | 枚举审计、结构化读写 | 禁止 `eval` / `new Function`；公式与域代码按 AST/声明式处理 |
| **Class B（嵌入明文脚本）** | PDF AcroForm JS（`/Names/JavaScript`、`/AA`、`/JS`） | 只读审计 + 显式 `office/stripScripts({ kind: "pdf_js" })` | **严格零 `eval`**，永不自动执行 |
| **Class C（二进制宏与原生组件）** | `.docm`/`.xlsm`/`.pptm` `vbaProject.bin`（CFBF/OLE2 + MS-OVBA）、ActiveX、OLE | **默认字节级无损透传**（`vbaProject.bin` SHA-256 与宏启用 Content-Type 100% 保留）；纯 TS 只读源码提取（`office/readScript`） | 仅在显式调用 `office/stripScripts({ kind: "vba" })` 时移除宏并转为 macro-free `.docx`/`.xlsx`/`.pptx`（0 COM 修复弹窗） |
| **Class D（Agent 驱动安全自动化）** | `office/runBatchScript` 声明式批量 DSL | 仅允许白名单操作、显式步数/耗时预算（`budget: { maxSteps, maxMs }`）、支持 `review` 提案模式、失败**原子回滚** | 严格零 `eval`，无任意 JS 沙箱逃逸面 |

> [!NOTE]
> 对仓库既有样本 `apps/demo/public/samples/xlsx-macros.xlsm` 的实测剖析显示，其 `xl/vbaProject.bin`（10,752 B，CFBF magic `d0 cf 11 e0 a1 b1 1a e1`）内含两个 **未压缩明文 ASCII** 流（`dir` 4,200 B 与 `ThisWorkbook` 4,200 B，分别含 `Attribute VB_Name = "ThisWorkbook"` 与 `Attribute VB_Name = "Module1"` 惰性注释）。因此 `extractVbaSourcesFromProjectBin` 应支持标准 MS-OVBA `0x01` 压缩流，并显式识别 `plaintext-stub` 编码，诚实返回 `encoding: "ms-ovba" | "plaintext-stub"`。

### 1.6 显式能力与保留清单 (`office/getCapabilities`)

`office/getCapabilities`（并挂载在 `openSession` / `getState` 返回摘要中）显式声明当前文档的：
- `handleGrammar` 与 `alignmentMode: "canonical-v2"`
- `mediaInventory`（类型、MIME、字节数、可写性）
- `scriptClasses`（检测到的 A/B/C/D 类别与条目数）
- `readWriteCapabilities` vs `passThroughParts`（只读透传部件清单）
- `preservationWarnings`（机器可读告警码）：
  - `MACRO_PRESERVED_READONLY`
  - `OFD_SEALED_INCREMENTAL_ONLY`
  - `VIDEO_REENCODE_UNSUPPORTED`
  - `PDF_JS_DETECTED_READONLY`
  - `EXTERNAL_MEDIA_LINK_DETECTED`
  - `ACTIVEX_OR_OLE_PASSTHROUGH`

---

## 2. v1 缺口诚实审计 (Honest Audit of v1 Gaps)

以下均基于当前分支实际源码核验：

| 缺口维度 | 源码位置 | 现状事实 | v2 解决方案 |
|---|---|---|---|
| **DOCX 段落计数漂移（读）** | [query-engine.ts](file:///packages/office-agent/src/query-engine.ts#L153-L169) (`parseDocxParagraphs`) | 对 `<w:body>` 用正则 `/<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/gu` 扁平扫描，**包含 `<w:tbl>` 单元格内嵌段落**，且输出 **1-based** 路径 `/body/p[idx]`。 | 统一使用 `CanonicalHandle`（`docx:n3` 与 `docx:t0:r1:c2:p0` 严格分离，全部 0-based）。 |
| **DOCX 段落计数漂移（写）** | [structural-verbs.ts](file:///packages/office-agent/src/structural-verbs.ts#L85-L136) (`findDocxParagraphSpans`) | 维护 `tblDepth` 计数器**跳过表格内 `<w:p>`**，但同样使用 **1-based** `/body/p[N]`。含表格文档在表格后的段落上，读与写必然错位！ | `office/query` 与 `office/mutate` 共享同一套顶层节点/表格路径解析器。 |
| **DOCX 工具索引基准不一致** | [tools.ts](file:///packages/docx-core/src/agent/tools.ts#L69-L85) | `NODE_INDEX_PROP` / `PARAGRAPH_INDEX_PROP` / `TABLE_INDEX_PROP` 均为 **0-based**，与上层 `office-agent` 的 1-based `/body/p[N]` 冲突。 | 以 `CanonicalHandle` 作为跨层唯一真源，旧索引参数保留兼容别名并标注弃用。 |
| **预览仅像素坐标 & 无 Set-of-Mark** | [preview-capture.ts](file:///packages/office-agent/src/preview-capture.ts#L195-L221) / [L288-L372](file:///packages/office-agent/src/preview-capture.ts#L288-L372) | `PreviewBox` 仅有像素 `x/y/width/height`，无 `normBox` / `nativeBox` / `handle` / `annotateMarks` / `region`；`extractDocxBoxes` 使用固定线框高度（`tbl=48`, `p=20`）；默认 `encoding: "base64"` 直接塞入 JSON。 | 升级为 `DualCoordinates` + Set-of-Mark `[#k]→handle` + `region` 裁剪 + 默认带外原生块。 |
| **MCP 与 LLM 适配器无原生多模态块** | [mcp.ts](file:///packages/office-agent/src/transports/mcp.ts#L40-L49) / [L246-L254](file:///packages/office-agent/src/transports/mcp.ts#L246-L254) | `serializeToolResult` 与内置 RPC `tools/call` 永远返回 `{ content: [{ type: "text", text: JSON.stringify(...) }] }`；`llm-adapters.ts` 仅有工具定义转换，无 `to*ToolResult` 多模态结果适配。 | MCP 原生发射 `{ type: "image" | "audio" }`；新增 `toOpenAIToolResult` / `toAnthropicToolResult` / `toGeminiToolResult`。 |
| **宏保存静默丢失提示 & 零治理** | [i18n.ts](file:///packages/office-interaction/src/i18n.ts#L3481) | `diagnostics.macroLoss` 仅静态提示“导出 `.xlsx` 会丢失 VBA 宏”；`packages/office-agent/src/*.ts` 中对 `vbaProject` / `videoFile` / `audioFile` / `JavaScript` 的处理引用数为 **0**。 | 落地 Class A–D 脚本治理、默认 `vbaProject.bin` 无损透传、纯 TS 只读提取与显式 `stripScripts`。 |

---

## 3. 竞品择优矩阵 (Cherry-Picked Competitive Matrix)

仅吸收 `iOfficeAI/OfficeCLI` 与 `genspark-ai/genoffice` 的优秀工程实践，明确拒绝不适合纯前端/高可靠性场景的做法：

| 维度 | 采纳自 `iOfficeAI/OfficeCLI` | 拒绝自 `OfficeCLI` | 采纳自 `genspark-ai/genoffice` | 拒绝自 `genoffice` | **Agentic Office UI v2 更进一步** |
|---|---|---|---|---|---|
| **寻址与操作** | 简洁路径/对象语义与结构化 JSON 批处理思路 | 无类型字符串拼装、与底层编辑器模型分离的双份状态 | 面向 Agent 的清晰工具粒度与结果摘要 | 依赖外部无状态渲染进程造成浏览器端不可用 | **读-写同构 `CanonicalHandle`** 贯穿核心模型、查询、修改、预览标注与 MCP |
| **视觉与多模态** | 局部截图/区域聚焦辅助校验 | 仅靠命令行导出图片文件、缺少结构化坐标映射 | Set-of-Mark 视觉编号辅助 Agent 选中对象 | 将大图 base64 直接嵌入文本上下文 | **`DualCoordinates` (`pxBox`/`normBox`/`nativeBox`) + 原生 image/audio 块 + 三大 LLM 适配器** |
| **音视频与时间轴** | 将重型转码与文档编辑解耦 | 强制要求本地安装二进制编解码依赖 | 保留未编辑页面与资源结构 | 忽视 OOXML `<p14:trim>` / `<p:timing>` 非破坏性参数 | **完整 5 步 A/V 生命周期**（无损提取、非破坏性 playback 参数、原地替换 + 未触碰页 SHA-256 = 100%） |
| **脚本与宏安全** | 显式声明不支持项与保留警告 | 隐式丢弃或无分类说明的宏处理 | 批量编辑前做结构校验 | 依赖动态代码执行或隐式跳过脚本审计 | **四类治理（A/B/C/D）**：默认 `vbaProject.bin` 100% 透传、纯 TS 只读提取、显式安全剥离、零 `eval` DSL + 原子回滚 |
| **验证门槛** | 真实 Office 打开验证思路 | 仅检查脚本退出码，缺乏字节级爆炸半径度量 | 任务级语义断言 | 缺乏跨格式统一冻结语料 | **冻结 v2 语料 + `C2 × M2 × P2` + 真实 MS Office 16.0 COM + 100% 透传 SHA-256 门禁** |

---

## 4. 精确 v2 TypeScript API 与 RPC 契约 (Exact v2 Contracts)

以下方法名与导出名与 `tests/editing-benchmark-corpus-v2/capabilities.json` 和 `tasks.json` **1:1 对齐**。

### 4.1 核心导出的纯函数（`@arcships/office-agent`）

```ts
export interface CanonicalHandle {
  format: "docx" | "xlsx" | "xlsm" | "pptx" | "ofd" | "pdf"
  raw: string
  // Format-specific structured fields
  nodeIndex?: number          // docx:n3 -> 3
  tableIndex?: number         // docx:t0:r1:c2:p0 -> 0
  rowIndex?: number
  colIndex?: number
  paragraphIndex?: number
  sheet?: string              // xlsx:Summary!B2:B5
  range?: string
  slideIndex?: number         // pptx:s0:el3 / pptx:s0:media:m1
  elementId?: string
  mediaId?: string
  pageIndex?: number          // ofd:p0:obj3 / pdf:p0:annot2
  objectId?: string
  annotIndex?: number
}

export function parseCanonicalHandle(raw: string): CanonicalHandle | null
export function formatCanonicalHandle(handle: Omit<CanonicalHandle, "raw">): string

export interface ExtractedVbaSource {
  streamName: string
  moduleName: string
  encoding: "ms-ovba" | "plaintext-stub"
  source: string
  readOnly: true
}
export function extractVbaSourcesFromProjectBin(bytes: Uint8Array): ExtractedVbaSource[]

export function toOpenAIToolResult(result: MultimodalToolResult): OpenAIToolResultPayload
export function toAnthropicToolResult(result: MultimodalToolResult): AnthropicToolResultPayload
export function toGeminiToolResult(result: MultimodalToolResult): GeminiToolResultPayload
```

### 4.2 新增与增强 RPC 清单（`OFFICE_AGENT_RPC_METHODS`）

| RPC 名称 | 关键入参 | 关键返回值 | 主要错误码 |
|---|---|---|---|
| `office/getCapabilities` | `{ sessionId }` | `{ handleGrammar, alignmentMode, mediaInventory[], scriptClasses[], readWrite[], passThroughParts[], preservationWarnings[] }` | `SESSION_NOT_FOUND` |
| `office/capturePreview` *(增强)* | `{ sessionId, pageIndex?, annotateMarks?, includeDualCoordinates?, region?, maxDimension?, encoding? }` | `{ width, height, mimeType, bytes|base64, boxes: (PreviewBox & { handle, dualCoordinates })[], marks?, regionApplied? }` | `INVALID_PARAMS` |
| `office/listMedia` | `{ sessionId }` | `{ media: MediaItem[] }`（含 `handle`, `part`, `mimeType`, `byteLength`, `sha256`, `kind`） | `SESSION_NOT_FOUND` |
| `office/inspectMedia` | `{ sessionId, part? , handle? }` | `MediaItem & { playback?, bookmarks?, captions? }` | `MEDIA_NOT_FOUND` |
| `office/extractMedia` | `{ sessionId, part?, handle?, encoding?: "bytes"|"base64" }` | `{ part, mimeType, byteLength, sha256, bytes?, base64? }` | `MEDIA_NOT_FOUND` |
| `office/replaceMedia` | `{ sessionId, part?, handle?, replacement, mimeType }` | `{ ok, part, oldSha256, newSha256, revision }` | `MEDIA_NOT_FOUND`, `POLICY_DENIED` |
| `office/updateMediaPlayback` | `{ sessionId, handle, trimStartMs?, trimEndMs?, fadeInMs?, fadeOutMs?, autoplay?, loop?, muted?, volume?, poster?, captions? }` | `{ ok, handle, playback, revision }` | `INVALID_PARAMS`, `FORMAT_UNSUPPORTED` |
| `office/sampleMedia` | `{ sessionId, part?, handle?, timestampsMs?, includeCaptions?, useAsrHook? }` | `{ part, captions[], frames[], transcript?, warnings[] }` | `MEDIA_NOT_FOUND` |
| `office/readMedia` | `{ sessionId, part?, handle?, maxBytes? }` | `{ part, mimeType, byteLength, mediaBlock: { type: "image"|"audio", data, mimeType } }`（MCP 原生内容块输出） | `MEDIA_NOT_FOUND`, `MEDIA_TOO_LARGE` |
| `office/inspectTimeline` | `{ sessionId, slideIndex }` | `{ slideIndex, effects: TimelineEffect[] }` | `FORMAT_UNSUPPORTED`, `INVALID_PARAMS` |
| `office/updateTimeline` | `{ sessionId, slideIndex, targetShapeId, durationMs?, delayMs?, trigger? }` | `{ ok, slideIndex, effect, revision }` | `FORMAT_UNSUPPORTED`, `INVALID_PARAMS` |
| `office/listScripts` | `{ sessionId }` | `{ items: Array<{ id, scriptClass: "A"|"B"|"C"|"D", kind, part?, handle?, summary, readOnly }> }` | `SESSION_NOT_FOUND` |
| `office/readScript` | `{ sessionId, part?, id? }` | `{ part, scriptClass, readOnly: true, sources: ExtractedVbaSource[] \| string }` | `SCRIPT_NOT_FOUND`, `ZERO_EVAL_VIOLATION` |
| `office/stripScripts` | `{ sessionId, kind: "vba" | "pdf_js" | "all_executable" }` | `{ ok, removedParts[], nextFormat?, nextContentType?, revision }` | `POLICY_DENIED`, `FORMAT_UNSUPPORTED` |
| `office/runBatchScript` | `{ sessionId, script: { version: "2.0", budget: { maxSteps, maxMs }, mode, steps[] } }` | `{ ok, rolledBack, executedSteps, results[], revision? }` | `BATCH_BUDGET_EXCEEDED`, `ZERO_EVAL_VIOLATION`, `TOOL_FAILED` |

---

## 5. v2 评估标准 (`C2 × M2 × P2`) 与 GO 门槛

### 5.1 权重分布（`capabilities.json`，总分 100）

- `V2.A`（读-写同构与双坐标）：**25** 分（4 项：`V2.A.01–04`）
- `V2.V`（带外多模态与原生内容块）：**25** 分（4 项：`V2.V.01–04`）
- `V2.AV`（音视频生命周期与时间轴）：**25** 分（4 项：`V2.AV.01–04`）
- `V2.S`（四类嵌入脚本与宏治理）：**25** 分（4 项：`V2.S.01–04`）

### 5.2 任务矩阵（`tasks.json`，24 项 `V01–V24`）

- `V01–V06`：CanonicalHandle 双射、DOCX 表格后 `docx:n3` 零漂移、多段单元格 `docx:t0:r1:c2:p0`、DOCX/PPTX 双坐标、`getCapabilities` 保留警告
- `V07–V12`：MCP 原生 `image`/`audio` 块、Set-of-Mark 绑定、`region` 裁剪、DOCX PNG / PPTX WAV `readMedia`、OpenAI/Anthropic/Gemini 结果适配器
- `V13–V18`：媒体盘点（WebM/WAV/PNG/WebVTT）、无损提取 SHA-256 一致、非破坏性 playback 更新、原地 poster 替换、字幕采样与 `<p:timing>` 更新
- `V19–V24`：DOCX 域代码（Class A）、XLSM Power Query M + `vbaProject.bin`（Class A+C）、默认 `vbaProject.bin` 100% 透传、纯 TS 只读 VBA 提取、显式剥离转 `.xlsx`（0 COM 错误）、PDF JS 审计剥离（Class B）+ `runBatchScript` 原子回滚（Class D）

### 5.3 GO 发布门槛 (`V2_THRESHOLDS`)

| 指标 | GO 门槛 |
|---|---|
| `C2`（能力覆盖率） | **`>= 95%`** |
| `M2`（任务完备率） | **`>= 95%`** |
| `P2`（精准度 / Oracle 通过率） | **`>= 98%`** |
| 未触碰部件 SHA-256 保持率 (`blastRadiusUntouched`) | **`=== 100%`** |
| `vbaProject.bin` 透传 SHA-256 保持率 (`vbaPassthrough`) | **`=== 100%`** |
| MS Office 16.0 COM 修复弹窗数 (`comRepairDialogs`) | **`=== 0`** |
| 原生多模态内容块合规率 (`nativeMultimodalCompliance`) | **`=== 100%`**（零 `>4096` 字符 text base64） |
| 零 `eval` 验证 (`zeroEvalVerified`) | **`=== true`** |
