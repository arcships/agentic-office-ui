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
      console.log("mutating", sessionId, call.tool)
      return true
    },
  },
})

// Register a live UI editor session without taking disposal ownership.
const attached = runtime.attach(liveEditorSession, {
  sessionId: "active-ui",
  fileName: "contract.docx",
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

### 4. All 6 Browser Transports (`@arcships/office-agent/transports`)

1. **MCP JSON-RPC Handler**: `createMcpHandler(bridge)` (`initialize`, `ping`, `tools/list`, `tools/call`, `resources/list`, `resources/read`)
2. **WebMCP (`navigator.modelContext`)**: `registerWebMcpTools(bridge)` (feature-detected, auto-syncs on session lifecycle events)
3. **WebSocket Reverse Tunnel**: `connectWebSocketBridge(bridge, { url, mode: "jsonrpc" | "mcp", authToken })`
4. **Window / MessagePort (`postMessage`)**: `attachWindowMessageBridge(bridge, { allowedOrigins })`, `attachMessagePortBridge(bridge, port)`, `createMessagePortClient(port)` (zero-copy `Transferable ArrayBuffer` payloads + strict `allowedOrigins` check)
5. **BroadcastChannel (same-origin cross-tab)**: `attachBroadcastChannelBridge(bridge)` & `createBroadcastChannelClient()`
6. **Global Handle (opt-in)**: `mountGlobalBridge(bridge, { propertyName: "__AGENTIC_OFFICE__", authToken })`

## Exports

- `@arcships/office-agent` — runtime, bridge, LLM adapters, protocol helpers, and all transports
- `@arcships/office-agent/protocol` — JSON-RPC 2.0 / MCP types, error codes, policy & event types, and pure TS base64 helpers
- `@arcships/office-agent/transports` — all 6 browser transport adapters

## License

Apache-2.0
