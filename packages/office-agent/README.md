# @arcships/office-agent

Browser-native headless **Office Agent Runtime**, JSON-RPC 2.0 / MCP bridge, LLM function-calling adapters, and 6 browser transports for `DOCX`, `XLSX`, `PPTX`, `PDF`, and `OFD` documents (with 50+ legacy format sniffing including `.wps`, `.et`, `.dps`, `.doc`, `.xls`, `.ppt`, `.odt`, `.ods`, `.odp`, and Apple iWork `.pages`/`.numbers`/`.key` preview extraction).

> 面向浏览器的无头 Office Agent 运行时、JSON-RPC 2.0 / MCP 桥接层、大模型工具适配器与 6 种浏览器传输通道，统一管理 `DOCX` / `XLSX` / `PPTX` / `PDF` / `OFD` 内存会话与实时 UI 会话。

## Quick Start

### 1. Open a single document headlessly

```ts
import { openOfficeSession } from "@arcships/office-agent"

await using session = await openOfficeSession(fileBytes, {
  fileName: "report.docx",
})

const tools = session.getAgentTools()
const result = await session.applyAgentTransaction(
  {
    calls: [{ tool: tools[0].name, args: {} }],
    expectedRevision: session.getDocumentRevision()?.revision,
  },
  { mode: "review", author: "agent" },
)
const savedBytes = await session.toBytes()
```

### 2. Multi-session Runtime with Policy & Concurrency Control

```ts
import { createOfficeAgentRuntime, createOfficeAgentBridge } from "@arcships/office-agent"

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

// Register a live UI editor session without taking disposal ownership.
// Optionally provide a `capturePreview` hook to capture live canvas/DOM previews.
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

// Or open a background in-memory session (format auto-detected via magic bytes).
const bg = await runtime.open(xlsxBytes, { fileName: "budget.xlsx" })

const bridge = createOfficeAgentBridge(runtime)
const rpcResponse = await bridge.handleRpc({
  jsonrpc: "2.0",
  id: 1,
  method: "office/listSessions",
})

runtime.detach(attached.sessionId)
await runtime.dispose()
```

### 3. LLM Tool Adapters (OpenAI / Anthropic / Gemini)

```ts
import {
  toOpenAITools,
  toAnthropicTools,
  toGeminiTools,
  dispatchLlmToolCall,
} from "@arcships/office-agent"

const openAiTools = toOpenAITools(bg.getAgentTools(), { namespace: bg.sessionId })
const anthropicTools = toAnthropicTools(bg.getAgentTools(), { namespace: bg.sessionId })
const geminiTools = toGeminiTools(bg.getAgentTools(), { namespace: bg.sessionId })

await dispatchLlmToolCall(runtime, {
  name: `${bg.sessionId}__read_workbook_summary`,
  arguments: {},
})
```

## Systematic Editing API (6 Pillars)

The runtime and JSON-RPC bridge expose a unified 6-pillar editing surface across all 5 formats (`DOCX`, `XLSX`, `PPTX`, `PDF`, `OFD`).

### Pillar 1 — Lifecycle

- **`office/createDocument`** (`runtime.create(spec)`): Create a valid OOXML/OFD document in memory from a structured spec or Markdown/JSON/outline:
  - DOCX: `{ format: "docx", markdown?, spec? }`
  - XLSX: `{ format: "xlsx", sheets? }`
  - PPTX: `{ format: "pptx", outline? }`
  - OFD: `{ format: "ofd", pages? }`
  Returns `{ session: OfficeSessionSummary }`.
- **`office/mergeTemplate`**: Delegate template substitution to the format's merge tool (`merge_template` / `merge_ofd_template`), handling split runs (e.g. `{{company_name}}` across multiple `<w:r>`/`<a:r>` nodes) and table repeat blocks (`{{#items}}...{{/items}}`) while keeping untouched ZIP parts byte-identical.
- **`office/extractContent`**: Extract normalized content from any of the 5 formats as `"markdown"`, `"json"`, or `"text"` (`{ sessionId, format? }` -> `{ sessionId, format, contentType, content }`).
- **`office/exportBytes`**: Serialize the active session back to bytes (preserving untouched parts whenever possible; supports `mode: "preserve" | "incremental" | "rewrite"`).
- **`office/exportOfdAsPdf`**: Convert an active OFD session to standard PDF bytes.

### Pillar 2 — L1 Inspection & Query

- **`office/query`**: Query elements across formats using unified selectors:
  - **DOCX**: `/body/p[N]`, `/body/tbl[N]`, `p:contains(text)`, `heading`, `table`, `comment`
  - **XLSX**: `Sheet!A1:B5`, `Sheet!A1`, `/sheet[N]`, `sheet:Summary`
  - **PPTX**: `slide[N]`, `slide[N] shape`, `slide[N] table`, `slide[N] notes`, `shape:contains(text)` (1-based when `N >= 1`)
  - **OFD / PDF**: `/page[N]`, `page[N] text`, `seal`, `annotation`
- **`office/get`**: Fetch a single resolved target matched by a selector or locator.

### Pillar 3 — L2 Structural Verbs & Atomic Batch Rollback

- **`office/mutate`**: Structured editing verb runner supporting `verb: "add" | "set" | "remove" | "move" | "swap" | "findReplace"`. Supports anchored placement via `after: "find:<substr>"` and `before: "find:<substr>"` and validates addresses strictly (e.g. rejecting invalid XLSX references such as `INVALID!999`).
- **`office/batch`**: Execute a sequence of operations (`{ sessionId, ops, atomic?: true }`). When `atomic` is `true` (default), the runtime snapshots the document bytes before running the batch; if any operation fails, it atomically rolls back to the pre-batch snapshot and returns:

```json
{
  "ok": false,
  "rolledBack": true,
  "failedIndex": 1,
  "error": "...",
  "errorCode": "INVALID_PARAMS"
}
```

### Pillar 4 — L3 Raw XML Escape Hatch (Strict Guards)

- **`office/rawListParts`**: List archive entries (path, byte length, content type) in the active OOXML/OFD package.
- **`office/rawGet`**: Read a single XML part by archive path.
- **`office/rawSet`**: Replace a single ZIP entry via `{ part, xml }` or surgical `{ part, find, replace }`, leaving every other archive entry SHA-256 byte-identical, then transparently reload the live session while keeping `sessionId` stable and bumping `revision`.

Strict security and integrity guards are always enforced on L3 calls:

- **XML well-formedness**: Pure-TS strict XML validator rejects unclosed or mismatched tags (e.g. `<w:body><unclosed>`) with `VALIDATION_FAILED` (`-32010`) — never relying on lenient HTML parsers.
- **Path traversal**: Rejects `..`, leading `/`, backslash escapes, and control characters with `POLICY_DENIED` (`-32004`).
- **Read-only policy**: Rejects mutations when `policy.readOnly === true` with `POLICY_DENIED` (`-32004`).
- **OFD seal protection**: Rejects mutations targeting signed OFD parts (`Signs/`, `Signature.xml`, `SignedValue.dat`, or signed page XML) with `POLICY_DENIED` (`-32004`).

### Pillar 5 — Self-Check & Discovery

- **`office/validate`**: Validates either a live `{ sessionId }` or raw `{ bytes | base64, format? }` (so corrupt files that cannot open can still be inspected). Returns `{ ok, format, issueCount, errorCount, warningCount, issues }`, covering structural and semantic fault classes `F01–F10`:
  - `BROKEN_RELATIONSHIP` (`F01`), `MALFORMED_XML` (`F02`), `MISSING_CONTENT_TYPE` (`F03`), `BROKEN_TABLE` / `EMPTY_HEADING` (`F04`)
  - `FORMULA_DIV0` (`F05`), `FORMULA_REF` (`F06`), `FORMULA_NAME` (`F07`)
  - `LAYOUT_OVERFLOW` / `LAYOUT_OVERLAP` (`F08`), `MISSING_SLIDE_REL` (`F09`), `MISSING_OFD_RESOURCE` (`F10`)
- **`office/capturePreview`**: Returns `{ width, height, mimeType: "image/png", base64, boxes }`. Uses the optional live `capturePreview` hook passed to `runtime.attach(session, { capturePreview })` in browser UI sessions, and falls back to a pure-TS headless PNG wireframe renderer (valid PNG signature, `IHDR`, `IDAT`, CRC32, `IEND`) plus structured bounding `boxes`.
- **`office/describe`**: Returns compact capability metadata, supported RPC methods, active session state, and tool schemas (supports `{ compact: true }` for token-efficient LLM context discovery).

### Pillar 6 — All 6 Browser Transports (`@arcships/office-agent/transports`)

1. **MCP JSON-RPC Handler**: `createMcpHandler(bridge)` (`initialize`, `ping`, `tools/list`, `tools/call`, `resources/list`, `resources/read`)
2. **WebMCP (`navigator.modelContext`)**: `registerWebMcpTools(bridge)` (feature-detected, auto-syncs on session lifecycle events)
3. **WebSocket Reverse Tunnel**: `connectWebSocketBridge(bridge, { url, mode: "jsonrpc" | "mcp", authToken })`
4. **Window / MessagePort (`postMessage`)**: `attachWindowMessageBridge(bridge, { allowedOrigins, authToken })`, `attachMessagePortBridge(bridge, port)`, `createMessagePortClient(port)` (zero-copy `Transferable ArrayBuffer` payloads, strict `allowedOrigins` check with silent drop + `onRejectedOrigin`, and `UNAUTHORIZED` error code on invalid `authToken`)
5. **BroadcastChannel (same-origin cross-tab)**: `attachBroadcastChannelBridge(bridge)` & `createBroadcastChannelClient()`
6. **Global Handle (opt-in)**: `mountGlobalBridge(bridge, { propertyName: "__AGENTIC_OFFICE__", authToken })`

## RPC Methods & Error Codes

`OFFICE_AGENT_RPC_METHODS` includes:

- Session & Transactions: `office/listSessions`, `office/openSession`, `office/closeSession`, `office/getState`, `office/listTools`, `office/callTool`, `office/applyTransaction`, `office/acceptProposal`, `office/rejectProposal`, `office/acceptAllProposals`, `office/rejectAllProposals`, `office/undo`, `office/redo`
- Lifecycle: `office/createDocument`, `office/mergeTemplate`, `office/extractContent`, `office/exportBytes`, `office/exportOfdAsPdf`
- L1 / L2 / L3: `office/query`, `office/get`, `office/mutate`, `office/batch`, `office/rawListParts`, `office/rawGet`, `office/rawSet`
- Self-Check & Discovery: `office/validate`, `office/capturePreview`, `office/describe`

`OFFICE_AGENT_RPC_ERROR_CODES`:

| Code | JSON-RPC Value | Meaning |
| --- | --- | --- |
| `REVISION_CONFLICT` | `-32001` | `expectedRevision` does not match current revision |
| `SESSION_NOT_FOUND` | `-32002` | Session ID does not exist |
| `SESSION_DISPOSED` | `-32003` | Session was already closed/disposed |
| `POLICY_DENIED` | `-32004` | Blocked by read-only policy, tool filter, path traversal, or OFD seal guard |
| `FORMAT_UNSUPPORTED` | `-32005` | Unrecognized or unsupported document format |
| `TOOL_FAILED` | `-32006` | Underlying format tool execution failed |
| `ABORTED` | `-32007` | Operation cancelled via `AbortSignal` |
| `UNAUTHORIZED` | `-32008` | Missing or invalid `authToken` on transport call |
| `SESSION_LIMIT_EXCEEDED` | `-32009` | Runtime `maxSessions` cap reached |
| `VALIDATION_FAILED` | `-32010` | Strict XML well-formedness or document validation check failed |
| `INVALID_PARAMS` | `-32602` | Invalid RPC arguments, selector, or address |

## v2 Architecture: Alignment, Native Multimodal Blocks, A/V & 4-Class Scripts

`@arcships/office-agent` v2 adds read-write isomorphism, out-of-band native multimodal content blocks, non-destructive video/audio lifecycle operations, and 4-class embedded script governance (zero `eval`, zero new npm dependencies):

- **Canonical handles (`parseCanonicalHandle` / `formatCanonicalHandle`)**: Deterministic 0-based bijective handles (`docx:n3`, `docx:t0:r1:c2:p0`, `xlsx:Model!B2:B5`, `pptx:s0:el5`, `pptx:s0:media:m1`, `ofd:p0:obj3`, `pdf:p0:annot2`).
- **Dual coordinates, SoM & region zoom (`office/capturePreview`)**: `includeDualCoordinates` emits `pxBox` + `normBox` (`[0..1]`) + `nativeBox` (`emu`/`mm`/`pt`/`twips`), `annotateMarks` binds `[#k]` marks directly to canonical handles, and `region` crops/zooms PNG previews bounded by `maxDimension`.
- **Native multimodal blocks & adapters**: Built-in MCP tools (`office_capturePreview`, `office_readMedia`) emit native `{ type: "image" | "audio", data, mimeType }` blocks without bloating text JSON (`<= 4096` chars). Use `toOpenAIToolResult`, `toAnthropicToolResult`, and `toGeminiToolResult` for provider-native multimodal tool results.
- **Media & timeline RPCs**: `office/listMedia`, `office/inspectMedia`, `office/extractMedia`, `office/readMedia`, `office/replaceMedia`, `office/updateMediaPlayback`, `office/sampleMedia`, `office/inspectTimeline`, `office/updateTimeline`.
- **4-class script & macro governance**:
  - `office/getCapabilities` (also attached to `openSession` / `getState`) reports `mediaInventory`, `scriptClasses`, `passThroughParts`, and `preservationWarnings` (e.g. `MACRO_PRESERVED_READONLY`).
  - `office/listScripts`, `office/readScript`, and `extractVbaSourcesFromProjectBin` (pure-TS CFBF / MS-OVBA read-only extraction supporting both `ms-ovba` and `plaintext-stub`).
  - `office/stripScripts` (`kind: "vba" | "pdf_js" | "all_executable"`).
  - `office/runBatchScript` (Class D zero-`eval` declarative batch DSL with `budget: { maxSteps, maxMs }`, `"review"` vs `"immediate"`, and atomic rollback).

## Exports

- `@arcships/office-agent` — runtime, bridge, LLM adapters, protocol helpers, and all transports
- `@arcships/office-agent/protocol` — JSON-RPC 2.0 / MCP types, `OFFICE_AGENT_RPC_METHODS`, `OFFICE_AGENT_RPC_ERROR_CODES`, policy & event types, and pure TS base64 helpers
- `@arcships/office-agent/transports` — all 6 browser transport adapters

## License

Apache-2.0
