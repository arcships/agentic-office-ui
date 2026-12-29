import type { DocPageDef } from "../../types"

export const AGENT_UI_API_DOCS_EN: DocPageDef[] = [
  // =========================================================================
  // 1. reference-selection
  // =========================================================================
  {
    slug: "reference-selection",
    group: "Agent 与交互",
    title: "Visual Reference Selection",
    enTitle: "Visual Reference Selection",
    description:
      "Turn text, objects, or drawn regions across all five formats into validated, relocatable reference events.",
    accent: "neutral",
    packages: ["@arcships/office-interaction", "@arcships/vue-ui"],
    demoRoute: "/docx-surface",
    sections: [
      {
        id: "overview",
        title: "Common Workflows & Responsibilities",
        blocks: [
          {
            type: "p",
            text: "In AI document apps, users frequently select a passage, cell, or region in a document and attach it to a chat prompt or comment. All five format surfaces (DOCX / XLSX / PPTX / PDF / OFD) implement the unified `OfficeReferenceSurfaceProps` and `OfficeReferenceSurfaceExposed` contract: hit-testing, cycling nested candidates, drawing regions, and emitting confirmation events are handled inside the component—your app only listens for events and decides how to use them.",
          },
          {
            type: "install",
            packages: ["@arcships/office-interaction", "@arcships/vue-ui"],
            title: "Install the reference contract and selection components",
          },
          {
            type: "table",
            headers: ["Common scenario", "Recommended mode", "How your app integrates"],
            rows: [
              [
                "Select content → send to AI chat",
                "`content` / `object`",
                "Listen to `@reference-confirm` and append `reference` and `snapshot` to your composer's reference chip list",
              ],
              [
                "Jump from a review comment back to the source",
                "`object` / `content`",
                "Persist `serializeOfficeObjectReference(event.reference)`; when the comment is clicked, call `resolveReference` followed by `scrollToReference`",
              ],
              [
                "Scanned PDF / region screenshot",
                "`region`",
                "Drag to produce a normalized rectangle (`[0..1]`), and optionally call `captureRegion()` to send a cropped image to a multimodal model",
              ],
            ],
          },
          {
            type: "table",
            headers: ["Responsibility", "Package", "Primary APIs / Components"],
            rows: [
              [
                "Hit-test contract, candidate cycling, and pure state machine",
                "@arcships/office-interaction",
                "`createOfficeSelectionSessionState` / `applyOfficeSelectionKeyboard` / `confirmOfficeCandidate`",
              ],
              [
                "Outline highlighting, region drawing, and annotation primitives",
                "@arcships/vue-ui",
                "`OfficeObjectOutlineLayer` / `OfficeRegionSelector` / `OfficeRegionAnnotator`",
              ],
              [
                "Format-specific locator creation, description, and relocation",
                "Format packages (vue-docx / vue-xlsx, etc.)",
                "`hitTest` / `describeReference` / `resolveReference` / `scrollToReference`",
              ],
              [
                "Reference list management, multi-select rules, and chat flow",
                "Your app",
                "Listen to the `confirm` event and wire it to your chat context, review workflow, or forms",
              ],
            ],
          },
          {
            type: "callout",
            variant: "tip",
            title: "Plug into chat and review UIs on your terms",
            text: "Once the user confirms a selection, the component emits a single `OfficeReferenceConfirmEvent` (with `additiveRequested` indicating whether Shift / Cmd was held). You can drop it straight into your chat input, anchor a review comment, or pass it to `@arcships/office-agent` session tools to propose edits. See [Agent & Interaction API](/#/docs/api-agent-interaction) for full types.",
          },
        ],
      },
      {
        id: "selection-modes",
        title: "Three Selection Modes & State Machine",
        blocks: [
          {
            type: "p",
            text: "Each surface interprets the user's next pointer or keyboard gesture based on the controlled `selectionMode` prop (typed as `OfficeSelectionMode`). The internal `phase` transitions deterministically between `idle`, `pointing`, `choosing`, and `drawing`:",
          },
          {
            type: "table",
            headers: ["Mode", "Best for", "Interaction & output", "Phase transitions (`phase`)"],
            rows: [
              [
                "`content`",
                "Selecting text, cell values, or formulas",
                "Drag-select text or cells to produce `text-range` / `cell` / `cell-range` references",
                "`idle -> pointing`",
              ],
              [
                "`object`",
                "Selecting paragraphs, tables, rows/columns, chart series, shapes, annotations, or seals",
                "Hover for outlines, click or use the keyboard to cycle nested candidates, and confirm a single object reference (up to 20 visible candidates)",
                "`idle -> pointing -> choosing`",
              ],
              [
                "`region`",
                "Cross-object regions, scanned PDFs, or complex layouts that are hard to split structurally",
                "Drag to draw a normalized rectangle (`[0..1]`) or sheet-anchored region (`SheetRegionPoint`), producing a `manual-region` reference",
                "`idle -> drawing`",
              ],
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "Drive candidate cycling and keyboard confirmation with pure functions",
            code: `import {
  applyOfficeSelectionKeyboard,
  confirmOfficeCandidate,
  createOfficeSelectionSessionState,
  type OfficeReferenceCandidatePreview,
} from "@arcships/office-interaction"

declare const candidates: readonly OfficeReferenceCandidatePreview[]

// 1. Initialize object-selection state (plain data, framework-agnostic)
let state = createOfficeSelectionSessionState({
  mode: "object",
  candidates,
})

// 2. Handle keyboard input (next/previous-candidate, enter-child, return-parent, dismiss, cancel)
const keyResult = applyOfficeSelectionKeyboard(state, { key: "ArrowDown" })
if (keyResult.handled) {
  state = keyResult.state
}

// 3. Confirm the active candidate to emit one OfficeReferenceConfirmEvent and clear transient candidates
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
            title: "Region draft origin & capture cleanup",
            text: "In `region` mode, the drag origin is emitted via `OfficeRegionDraftStart` (distinguishing `page`, `slide`, and `sheet` coordinate spaces); accidental zero-area drags are automatically ignored. If you call `captureRegion()`, remember to invoke `releaseRegionCapture(capture)` when replacing the capture or unmounting the component to free the Object URL.",
          },
        ],
      },
      {
        id: "confirm-event-validation",
        title: "Serialization & Runtime Validation",
        blocks: [
          {
            type: "p",
            text: "The `reference` field on `OfficeReferenceConfirmEvent` is a `schemaVersion: 1` discriminated union (keyed by `format`: `docx` / `xlsx` / `pptx` / `pdf` / `ofd`) carrying the document revision, object kind, format-specific `locator`, relocation `fingerprint`, and `reliability` scores.",
          },
          {
            type: "code",
            lang: "ts",
            title: "Core data structures (@arcships/office-interaction)",
            code: `interface OfficeReferenceConfirmEvent {
  reference: OfficeObjectReference // schemaVersion: 1, format, kind, locator, reliability
  snapshot?: OfficeReferenceSnapshot // { label, path, content?: { text?, value?, formula?, truncated? } }
  trigger: "pointer" | "keyboard" | "touch" | "programmatic"
  additiveRequested: boolean // True when Shift / Cmd is held to append to the existing list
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
            title: "Validate before crossing process boundaries or persisting",
            code: `import {
  deserializeOfficeObjectReference,
  OfficeInteractionValidationError,
  parseOfficeObjectReference,
  parseOfficeReferenceConfirmEvent,
  serializeOfficeObjectReference,
} from "@arcships/office-interaction"

export function persistConfirmedEvent(rawEvent: unknown): string {
  // Validates trigger, schemaVersion, format, and kind/locator pairing
  const validated = parseOfficeReferenceConfirmEvent(rawEvent)
  // Serializes with canonical key ordering for deterministic hashing, deduplication, and snapshot diffs
  return serializeOfficeObjectReference(validated.reference)
}

export function restoreReference(jsonText: string) {
  try {
    const ref = deserializeOfficeObjectReference(jsonText)
    return parseOfficeObjectReference(ref)
  } catch (error) {
    if (error instanceof OfficeInteractionValidationError) {
      console.error("Reference validation failed:", error.issues)
    }
    throw error
  }
}`,
          },
          {
            type: "ul",
            items: [
              "Strict allowlist validation: unknown fields fail with `INVALID_VALUE`, while mismatched `format` / `locator` pairs fail with `FORMAT_MISMATCH` or `KIND_LOCATOR_MISMATCH`.",
              "`fingerprint` stores `exactText`, `prefixText`, `suffixText`, `objectName`, `contentHash`, and `ancestorKeys` (text capped at 256 characters) so targets can be relocated after edits.",
              "Unified `OfficeReferenceErrorCode` values: `INVALID_REFERENCE`, `REVISION_CHANGED`, `HIT_TEST_FAILED`, `DESCRIBE_FAILED`, `RESOLVE_FAILED`, `CAPTURE_UNSUPPORTED`, `CAPTURE_LIMIT_EXCEEDED`, `PROVIDER_FAILED`, and `ABORTED`.",
            ],
          },
        ],
      },
      {
        id: "relocation-flow",
        title: "Relocating References After Document Edits",
        blocks: [
          {
            type: "p",
            text: "After a document is edited, repaginated, or reopened, relocate the target and fetch fresh content in three steps: `resolveReference` → `describeReference` → `scrollToReference`:",
          },
          {
            type: "ol",
            items: [
              "Call `surface.resolveReference(reference)` to check whether the reference still resolves against the current revision (returns `ResolveReferenceResult`).",
              "When the status is `exact` or `relocated`, pass the updated `reference` to `describeReference(nextRef, signal)` to read the latest text, value, formula, and summary.",
              "When the status is `ambiguous`, present the returned candidates for the user to disambiguate; when `not-found` or `unsupported`, retain the original `snapshot` for historical context.",
              "Call `surface.scrollToReference(resolvedRef)` so the surface loads the right page, sheet, or slide and scrolls/highlights the target into view.",
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "Relocate-and-jump helper",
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
            title: "Browse full type signatures",
            text: "See [Agent & Interaction API](/#/docs/api-agent-interaction) for complete signatures of the state machine functions, reference union types, and serialization helpers.",
          },
          {
            type: "demo-card",
            title: "DOCX Surface Reference Demo",
            desc: "Try content / object / region selection modes, nested candidate cycling, and relocation highlights on a live DOCX page.",
            to: "/docx-surface",
            accent: "docx",
            cta: "Open DOCX Surface",
          },
          {
            type: "demo-card",
            title: "XLSX Surface Reference Demo",
            desc: "Try referencing and jumping to cells, ranges, table rows/columns, chart series, and drawings in a spreadsheet.",
            to: "/xlsx-surface",
            accent: "xlsx",
            cta: "Open XLSX Surface",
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
    title: "In-Memory Agent Runtime & MCP",
    enTitle: "In-Memory Agent Runtime & MCP",
    description:
      "Unify in-memory sessions, proposal review, MCP integration, and 6 browser transports across all five formats.",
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
        title: "Use Cases & Core Capabilities",
        blocks: [
          {
            type: "p",
            text: "`@arcships/office-agent` is a framework-agnostic, in-memory Agent runtime. It ships a JSON-RPC 2.0 / MCP interface (42 RPC methods and 27 built-in MCP tools), multimodal adapters for three major LLM providers, and 6 browser transports—so interactive UI copilot workflows and headless Node.js / Worker scripts share the exact same contract.",
          },
          {
            type: "install",
            packages: ["@arcships/office-agent"],
            title: "Install the Agent runtime (pair with format core packages as needed)",
          },
          {
            type: "table",
            headers: ["Scenario", "Recommended entry", "What it solves"],
            rows: [
              [
                "Background scripts & batch pipelines",
                "`openOfficeSession`",
                "Auto-disposes with `await using`; read, run transactional edits, and round-trip export in Node.js / Workers without rendering UI",
              ],
              [
                "Live in-page AI review copilot",
                "`createOfficeAgentRuntime().attach()`",
                "Attaches to an already-open editor session; `review` mode creates change proposals that users accept or reject without reloading the file",
              ],
              [
                "OpenAI / Anthropic / Gemini integration",
                "`toOpenAITools` / `toAnthropicTools` / `toGeminiTools`",
                "Routes namespaced tool calls to the right session and strips bulky base64 payloads from JSON text into native image and audio blocks",
              ],
              [
                "MCP / WebMCP / iframe messaging",
                "`@arcships/office-agent/transports`",
                "Shares one Bridge and policy layer across MCP clients, cross-tab channels, and reverse WebSocket connections",
              ],
            ],
          },
          {
            type: "ul",
            items: [
              "**Zero Vue dependency**: Pure TypeScript that runs directly in Node.js, Web Workers, Electron main processes, or vanilla TS browser apps.",
              "**Content-based format sniffing**: Built-in 5-stage detection covering 50+ formats (including WPS/ET/DPS, legacy OLE2, ODF, and preview PDF extraction from Apple iWork archives).",
              "**Lazy core package loading**: `@arcships/docx-core`, `@arcships/xlsx-core`, `@arcships/pptx-core`, `@arcships/ofd-core`, and `@arcships/vue-pdf/headless` are optional peerDependencies loaded only when that format is opened.",
              "**Built-in security utilities**: Pure-TS base64 codecs, PNG encoder, XML well-formedness validator, and read-only CFBF/MS-OVBA parser—strictly allowlisted, with zero `eval`.",
            ],
          },
          {
            type: "table",
            headers: ["Import path", "Contents"],
            rows: [
              [
                "`@arcships/office-agent`",
                "Runtime, Bridge, LLM adapters, `CanonicalHandle`, preview capture, media/timeline/script managers, plus re-exports from `protocol` and `transports`",
              ],
              [
                "`@arcships/office-agent/protocol`",
                "JSON-RPC 2.0 / MCP types, `OFFICE_AGENT_RPC_METHODS` (42 items), `OFFICE_AGENT_RPC_ERROR_CODES`, policy/event types, and pure-TS `bytesToBase64` / `base64ToBytes`",
              ],
              [
                "`@arcships/office-agent/transports`",
                "`createMcpHandler`, `registerWebMcpTools`, `connectWebSocketBridge`, `attachWindowMessageBridge`, `attachMessagePortBridge`, `attachBroadcastChannelBridge`, `mountGlobalBridge`",
              ],
            ],
          },
        ],
      },
      {
        id: "runtime-quickstart",
        title: "openOfficeSession & createOfficeAgentRuntime",
        blocks: [
          {
            type: "p",
            text: "For a single file, `openOfficeSession` paired with `await using` is the shortest path and cleans up automatically. When coordinating multiple documents or attaching live editor UIs, use `createOfficeAgentRuntime` for session lifecycle and policies, and wrap it with `createOfficeAgentBridge` to expose JSON-RPC 2.0.",
          },
          {
            type: "code",
            lang: "ts",
            title: "Single-file headless script (openOfficeSession)",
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
            title: "Multi-session runtime, policy guards, and RPC bridge",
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

// 1. Attach a live editor session (optionally provide capturePreview for screenshots)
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

// 2. Open a headless in-memory session (format auto-detected from bytes)
const bg = await runtime.open(xlsxBytes, { fileName: "budget.xlsx" })

// 3. Create the unified JSON-RPC 2.0 bridge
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
        title: "Canonical Handles, [#k] Marks & Proposal Review",
        blocks: [
          {
            type: "p",
            text: "Reads and writes share the exact same identifier (`parseCanonicalHandle` / `formatCanonicalHandle`). Combined with multi-space preview coordinates (`pxBox` / `normBox` / `nativeBox`), visual `[#k]` annotations map directly to editing tools—so models never have to guess which object to modify from pixels.",
          },
          {
            type: "table",
            headers: ["Format", "`CanonicalHandle` example", "Native unit (`nativeBox.unit`)"],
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
            title: "Proposal review, optimistic concurrency, and undo/redo",
            code: `import {
  formatCanonicalHandle,
  parseCanonicalHandle,
} from "@arcships/office-agent"
import { OFFICE_AGENT_RPC_ERROR_CODES } from "@arcships/office-agent/protocol"

const parsed = parseCanonicalHandle("pptx:s0:el5")
const canonical = formatCanonicalHandle(parsed) // "pptx:s0:el5"

// Pass expectedRevision for pre-write checks; returns -32001 (REVISION_CONFLICT) if stale
const res = await bridge.handleRpc({
  jsonrpc: "2.0",
  id: 2,
  method: "office/applyTransaction",
  params: {
    sessionId: bg.sessionId,
    mode: "review", // or "immediate"
    author: "copilot",
    expectedRevision: "rev-3",
    calls: [{ tool: "write_cells", args: { cells: [{ cell: "B2", value: 42 }] } }],
  },
})

if ("error" in res && res.error.code === OFFICE_AGENT_RPC_ERROR_CODES.REVISION_CONFLICT) {
  // Call office/getState to fetch the latest revision, then retry
}

// Accept or reject individual proposals, plus unified undo / redo
await bridge.handleRpc({ jsonrpc: "2.0", id: 3, method: "office/acceptProposal", params: { sessionId: bg.sessionId, proposalId: "prop_1" } })
await bridge.handleRpc({ jsonrpc: "2.0", id: 4, method: "office/rejectProposal", params: { sessionId: bg.sessionId, proposalId: "prop_2" } })
await bridge.handleRpc({ jsonrpc: "2.0", id: 5, method: "office/undo", params: { sessionId: bg.sessionId } })
await bridge.handleRpc({ jsonrpc: "2.0", id: 6, method: "office/redo", params: { sessionId: bg.sessionId } })`,
          },
          {
            type: "callout",
            variant: "info",
            title: "Dual coordinates & [#k] marks (office/capturePreview)",
            text: "Enable `includeDualCoordinates` to return `pxBox` (canvas pixels), `normBox` (`[0..1]`), and `nativeBox` (`emu`/`mm`/`pt`/`twips`) simultaneously. Enable `annotateMarks` to bind `[#k]` labels directly to each `CanonicalHandle`, and pass `region` + `maxDimension` for cropped high-detail captures. In DOM-less Node environments, a pure-TS PNG wireframe preview is generated automatically.",
          },
        ],
      },
      {
        id: "llm-adapters",
        title: "OpenAI / Anthropic / Gemini Multimodal Adapters",
        blocks: [
          {
            type: "p",
            text: "Built-in adapters convert `OfficeAgentToolDefinition` arrays directly into provider tool schemas and route calls back to the target session via prefixes such as `sessionId__toolName`. Tool results automatically split images and audio into native content blocks while stripping base64 strings longer than 4,096 characters from the JSON text to protect your context window.",
          },
          {
            type: "code",
            lang: "ts",
            title: "Schema conversion, call dispatch, and multimodal result wrapping",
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

// 1. Build provider-specific tool definitions
const openAiTools = toOpenAITools(tools, opts)
const anthropicTools = toAnthropicTools(tools, opts)
const geminiTools = toGeminiTools(tools, opts)

// 2. Dispatch a model-initiated tool call
const rawResult = await dispatchLlmToolCall(runtime, {
  name: \`\${session.sessionId}__read_workbook_summary\`,
  arguments: {},
})

// 3. Wrap as native multimodal payloads (large base64 strings are stripped from JSON text)
const openAiMessage = toOpenAIToolResult("call_123", rawResult)
const anthropicBlock = toAnthropicToolResult("toolu_123", rawResult)
const geminiPart = toGeminiToolResult("read_workbook_summary", rawResult)`,
          },
        ],
      },
      {
        id: "browser-transports",
        title: "6 Browser Transports",
        blocks: [
          {
            type: "p",
            text: "All transport layers are exported from `@arcships/office-agent/transports` and share the same `OfficeAgentBridge` and policy checks—covering MCP clients, sandboxed iframes, multi-tab sync, desktop reverse connections, and debugging hooks.",
          },
          {
            type: "table",
            headers: ["Transport", "Exported helper", "Security & capability highlights"],
            rows: [
              [
                "MCP JSON-RPC handler",
                "`createMcpHandler(bridge, options)`",
                "Supports `initialize`, `ping`, `tools/list`, `tools/call`, `resources/list`, and `resources/read`; 27 built-in tools emit native `image`/`audio` blocks",
              ],
              [
                "WebMCP (`navigator.modelContext`)",
                "`registerWebMcpTools(bridge, options)`",
                "Feature-detects browser support and keeps tool registration in sync as sessions open and close",
              ],
              [
                "Reverse WebSocket bridge",
                "`connectWebSocketBridge(bridge, options)`",
                "Supports both `jsonrpc` and `mcp` wire modes, exponential-backoff reconnect, and `authToken` verification",
              ],
              [
                "Window / MessagePort (`postMessage`)",
                "`attachWindowMessageBridge` / `attachMessagePortBridge` / `createMessagePortClient`",
                "Zero-copy `Transferable` `ArrayBuffer` support, strict `allowedOrigins` allowlist, and `onRejectedOrigin` callback",
              ],
              [
                "BroadcastChannel (same-origin tabs)",
                "`attachBroadcastChannelBridge` / `createBroadcastChannelClient`",
                "Serverless synchronization of Office sessions across browser tabs on the same origin",
              ],
              [
                "Global debug hook (opt-in)",
                "`mountGlobalBridge(bridge, options)`",
                "Explicitly mounts onto `globalThis.__AGENTIC_OFFICE__` with optional `authToken`; cleanly removed on `dispose()`",
              ],
            ],
          },
          {
            type: "code",
            lang: "ts",
            title: "Enable transports on demand",
            code: `import {
  attachBroadcastChannelBridge,
  attachWindowMessageBridge,
  connectWebSocketBridge,
  createMcpHandler,
  mountGlobalBridge,
  registerWebMcpTools,
} from "@arcships/office-agent/transports"

// 1. Standard MCP handler
const mcp = createMcpHandler(bridge, { includeBuiltInTools: true })

// 2. WebMCP (auto-registers when navigator.modelContext is available)
const webMcp = registerWebMcpTools(bridge)

// 3. Reverse WebSocket connection
const ws = connectWebSocketBridge(bridge, {
  url: "wss://agent.internal.example/office",
  mode: "mcp",
  authToken: sessionToken,
})

// 4. Cross-iframe postMessage (strict origin allowlist)
const winHandle = attachWindowMessageBridge(bridge, {
  allowedOrigins: ["https://host.example.com"],
  authToken: sessionToken,
})

// 5. Same-origin cross-tab BroadcastChannel
const bcHandle = attachBroadcastChannelBridge(bridge)

// 6. Opt-in hook for automated tests / DevTools
const globalHandle = mountGlobalBridge(bridge, {
  propertyName: "__AGENTIC_OFFICE__",
  authToken: sessionToken,
})`,
          },
        ],
      },
      {
        id: "six-pillars-multimodal-scripts",
        title: "Six Editing Pillars, Media & Script Governance",
        blocks: [
          {
            type: "p",
            text: "The runtime exposes 6 uniform capability pillars across all five formats (42 RPC methods total) with explicit error codes (`-32001` through `-32015`, plus `-32602` for invalid params):",
          },
          {
            type: "table",
            headers: ["Module", "Key RPC methods", "Safety & integrity guarantees"],
            rows: [
              [
                "Pillar 1: Create & export",
                "`office/createDocument` / `mergeTemplate` / `extractContent` / `exportBytes` / `exportOfdAsPdf`",
                "Create documents from Markdown, JSON, or outlines; template merges preserve untouched parts verbatim",
              ],
              [
                "Pillar 2: L1 query",
                "`office/query` / `office/get`",
                "Unified cross-format selectors (`/body/p[N]`, `Sheet!A1:B5`, `slide[N] shape`, `/page[N]`, `seal`)",
              ],
              [
                "Pillar 3: L2 structural mutations & batching",
                "`office/mutate` / `office/batch`",
                "Supports `add`, `set`, `remove`, `move`, `swap`, and `findReplace`; `atomic: true` rolls back on failure",
              ],
              [
                "Pillar 4: L3 raw XML access",
                "`office/rawListParts` / `office/rawGet` / `office/rawSet`",
                "Pure-TS XML well-formedness check (`-32010`), path-traversal guard (`-32004`), and OFD seal-file protection",
              ],
              [
                "Pillar 5: Validation & introspection",
                "`office/validate` / `office/capturePreview` / `office/describe` / `office/getCapabilities`",
                "Checks common F01–F10 faults (broken relationships, corrupt XML, formula errors, layout overflow, missing OFD resources)",
              ],
              [
                "Audio, video & timeline",
                "`office/listMedia` / `inspectMedia` / `extractMedia` / `readMedia` / `replaceMedia` / `updateMediaPlayback` / `sampleMedia` / `inspectTimeline` / `updateTimeline`",
                "Emits native `image` / `audio` blocks under MCP; parses WebVTT subtitles (`parseWebVtt`) and replaces media streams cleanly",
              ],
              [
                "Four-class embedded script governance",
                "`office/listScripts` / `office/readScript` / `office/stripScripts` / `office/runBatchScript`",
                "Class A (field codes / formulas / Power Query M), Class B (PDF AcroForm JS), Class C (pure-TS read-only `vbaProject.bin` extraction), and Class D (allowlisted batch DSL with `maxSteps` / `maxMs` budgets and rollback)",
              ],
            ],
          },
          {
            type: "callout",
            variant: "warning",
            title: ".xlsm macros are preserved verbatim by default and can be stripped explicitly",
            text: "`@arcships/xlsx-core` preserves `xl/vbaProject.bin`, `customXml/**`, and macro Content-Types verbatim on `.xlsm` round-trips, advertising `MACRO_PRESERVED_READONLY` in `office/getCapabilities`. When your ingestion pipeline needs executable code removed, call `office/stripScripts` with `kind: \"vba\" | \"pdf_js\" | \"all_executable\"`.",
          },
          {
            type: "callout",
            variant: "tip",
            title: "Continue reading",
            text: "See [Agent & Interaction API](/#/docs/api-agent-interaction) for full TypeScript signatures, [Agent Tool Schema Reference](/#/docs/agent-tool-schema) for all 42 JSON-RPC methods, 27 built-in MCP tools, 91 format session tools, and 20 error codes, and [Open-Source Evals & Benchmarks](/#/docs/benchmarks) for evaluation methodology and reproduction commands.",
          },
          {
            type: "demo-card",
            title: "Agent Workspace Demo",
            desc: "Try attaching multi-format sessions, inspecting proposal diffs, reviewing tool call logs, and debugging MCP transports in the browser.",
            to: "/agent-workspace",
            accent: "neutral",
            cta: "Open Agent Workspace",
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
    title: "Shared UI Components & Blocks",
    enTitle: "Shared UI Components & Blocks",
    description:
      "Overview of the 10 document workflow Blocks, shared chrome framework, and UI primitives.",
    accent: "neutral",
    packages: ["@arcships/vue-ui", "@arcships/office-interaction"],
    demoRoute: "/components",
    sections: [
      {
        id: "business-blocks",
        title: "10 Document Workflow Blocks",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-ui` ships 10 ready-to-use document workflow Blocks. All styles are scoped with `--office-*` CSS variables and never leak globally, so they drop cleanly into existing Vue 3, Tailwind, Element Plus, or Ant Design Vue apps.",
          },
          {
            type: "install",
            packages: ["@arcships/vue-ui", "@arcships/office-interaction"],
            title: "Install the shared UI component library",
          },
          {
            type: "table",
            headers: ["Component", "Purpose & features", "Companion exports / integration tips"],
            rows: [
              [
                "`CsvViewer`",
                "Read-only CSV / TSV preview with UTF-8/UTF-16 BOM handling, RFC 4180 parsing, delimiter auto-detection, virtual scrolling, and search highlights",
                "Reuse `parseCsvText` / `decodeCsvBuffer` / `serializeCsv` in Workers or scripts for preprocessing",
              ],
              [
                "`FileSystem`",
                "Finder-style file explorer with `icons`, `list`, `columns`, and `gallery` views, filtering/sorting, and keyboard navigation",
                "Mount `DocxViewer` / `XlsxViewer` / `PdfViewer` in the `#preview` slot; pair with `buildFileSystemIndex` for fast search",
              ],
              [
                "`SchemaBuilder`",
                "Structured extraction schema editor supporting nested objects/arrays, enums, drag/keyboard reordering, and Form/JSON views",
                "Pair with `parseJsonSchema`, `serializeSchemaBuilderSchema`, and `validateSchemaBuilderSchema` for import, validation, and saving",
              ],
              [
                "`FileUpload`",
                "Drag-and-drop uploader with built-in MIME, extension, and size validation plus an optional file list",
                "Handle `files-accepted` to open files in the matching viewer, and `files-rejected` to surface validation reasons",
              ],
              [
                "`FileThumbnail`",
                "Document and image thumbnail card with configurable aspect ratios, loading state, error fallback, and fade-in",
                "Pairs nicely with the `FileSystem` gallery view or document-splitting lists",
              ],
              [
                "`SignaturePad`",
                "Hand-drawn and typed e-signature pad (powered by `signature_pad`) with clear, confirm, preview, and stylus pressure support",
                "Bind `v-model:signature` to apply the output to PDF / OFD seals or form fields",
              ],
              [
                "`ESignatureFields`",
                "E-signature field review and signing panel distinguishing Signed / Unsigned states with preview export",
                "Guide signers sequentially to the next unsigned field",
              ],
              [
                "`BoundingBoxCitations`",
                "OCR / LLM citation box overlay and verification panel with Actual vs. Expected comparison and synced page highlights",
                "Selecting a field highlights its source region on the page—ideal for invoices and extraction QA",
              ],
              [
                "`LayoutBlocks`",
                "OCR layout block list and page overlay showing block type, confidence, page number, and safe Markdown preview",
                "Overlay on PDF / OFD pages to inspect layout detection quality",
              ],
              [
                "`DocumentSplits`",
                "Document split manager with thumbnail previews, add/remove controls, and drag/keyboard reordering",
                "Ideal for splitting multi-page scans into individual documents",
              ],
            ],
          },
        ],
      },
      {
        id: "shared-office-chrome",
        title: "Shared Interface Chrome (Design System v2)",
        blocks: [
          {
            type: "p",
            text: "All five viewers and editors share one toolbar and pane chrome: crisp `0.5px` hairlines, full keyboard navigation, three-tier responsive collapse, and light/dark theming. You can also compose these primitives directly to build custom editor shells:",
          },
          {
            type: "table",
            headers: ["Component", "Responsibility", "Common props / events"],
            rows: [
              [
                "`OfficeRibbon`",
                "Dual-mode Ribbon / Viewer top bar with tabs, groups, undo/redo/save controls, and mobile collapse",
                "`tabs` / `activeTab` / `variant` (`\"ribbon\" | \"viewer\"`) / `navOpen` / `inspectorOpen` / `canUndo` / `canRedo` / `canSave`",
              ],
              [
                "`OfficeNavPane`",
                "Left navigation pane (outline, thumbnails, sheets, bookmarks) supporting `docked` and `overlay` modes",
                "`open` / `tabs` / `activeTab` / `presentation` (`\"docked\" | \"overlay\"`) / `width`",
              ],
              [
                "`OfficeInspectorPane`",
                "Right inspector pane (properties, comments, revisions, objects) supporting desktop `docked`, `overlay-right`, and mobile `bottom-sheet`",
                "`tabs` / `activeTab` / `presentation` (`\"docked\" | \"overlay-right\" | \"bottom-sheet\"`) / `scopeLabel`",
              ],
              [
                "`OfficeSelectionOverlay`",
                "Contextual floating action bar tailored to `text`, `range`, `object`, and `region` selections",
                "`kind` / `actions` / `activeIds` / `compact` / `inline` / `disabled`; `@action`",
              ],
              [
                "`OfficeStatusBar`",
                "Bottom status bar with page counter, status badge, screen-reader error/warning announcements, view switchers, and zoom controls",
                "`page` / `totalPages` / `status` / `leftItems` / `statusBadge` / `viewModes` / `zoom` / `isMobile`",
              ],
              [
                "`OfficeFindBar`",
                "Shared find/replace bar with IME composition safety, case/whole-word/regex toggles, and `aria-live` updates",
                "`query` / `caseSensitive` / `wholeWord` / `regex` / `showReplace`; `@previous` / `@next` / `@close`",
              ],
            ],
          },
          {
            type: "p",
            text: "Also exported: `OfficeToolbar`, `OfficeToolbarGroup`, `OfficeToolbarSeparator`, `OfficePageControl`, `OfficeZoomControl`, `OfficeSearchPopover`, `OfficeEmptyState`, `OfficeErrorState`, `OfficeLoadingState`, `DocumentViewerSidebar`, and Reka UI-based primitives: `OfficeButton`, `OfficeIconButton`, `OfficeInput`, `OfficeTextarea`, `OfficeSelect`, `OfficeDropdownMenu`, `OfficeContextMenu`, `OfficeDialog`, `OfficeSheet`, `OfficePopover`, `OfficeTooltip`, `OfficeTabs`, `OfficeToggle`, and `OfficeToastProvider` / `useOfficeToast`.",
          },
        ],
      },
      {
        id: "block-code-examples",
        title: "Integration Examples",
        blocks: [
          {
            type: "code",
            lang: "vue",
            title: "FileSystem with four views and a custom #preview slot",
            code: `<script setup lang="ts">
import { ref } from "vue"
import { FileSystem, type FileSystemItem, type FileSystemView } from "@arcships/vue-ui"
import "@arcships/vue-ui/style.css"
import "@arcships/vue-ui/theme.css"

const items = ref<FileSystemItem[]>([
  { id: "root-contracts", name: "Contracts", type: "folder", children: [] },
  { id: "doc-1", name: "annual-report.docx", type: "file", size: 248320 },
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
      @open-file="(item) => console.log('Open file:', item.name)"
    >
      <template #preview="{ item, url }">
        <div class="app-preview">
          <p>Previewing: {{ item.name }}</p>
          <a v-if="url" :href="url" target="_blank" rel="noreferrer">Download original</a>
        </div>
      </template>
    </FileSystem>
  </div>
</template>`,
          },
          {
            type: "code",
            lang: "ts",
            title: "SchemaBuilder import, validation, and serialization",
            code: `import {
  parseJsonSchema,
  serializeSchemaBuilderSchema,
  validateSchemaBuilderSchema,
} from "@arcships/vue-ui"

// Convert a JSON Schema from your backend into editor state
const schema = parseJsonSchema({
  type: "object",
  properties: {
    invoiceNo: { type: "string", description: "Invoice number" },
    amount: { type: "number", description: "Total amount (tax incl.)" },
  },
  required: ["invoiceNo"],
})

// Check for duplicate sibling names, empty keys, and invalid types
const issues = validateSchemaBuilderSchema(schema)
if (issues.length === 0) {
  const jsonSchema = serializeSchemaBuilderSchema(schema)
  console.log(jsonSchema)
}`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "Explore full Props / Events / Slots",
            text: "See [UI Blocks, Chrome & Theming API](/#/docs/api-ui-blocks) for complete signatures of the 10 workflow Blocks, shared chrome, helper composables, and Reka primitives.",
          },
          {
            type: "demo-card",
            title: "Shared Components Gallery",
            desc: "Try CsvViewer, SignaturePad, ESignatureFields, BoundingBoxCitations, LayoutBlocks, DocumentSplits, and UI primitives live.",
            to: "/components",
            accent: "neutral",
            cta: "Browse Component Gallery",
          },
          {
            type: "demo-card",
            title: "FileSystem Four-View Workbench",
            desc: "Explore icons, list, columns, and gallery views with filtering, sorting, keyboard navigation, and the #preview slot.",
            to: "/file-system",
            accent: "neutral",
            cta: "Open FileSystem Demo",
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
    title: "Theming, Design Tokens & Kubai Icons",
    enTitle: "Theming, Design Tokens & Kubai Icons",
    description:
      "Switch light/dark themes and density, override the five format accents, tune 0.5px hairlines, and register custom icons.",
    accent: "neutral",
    packages: ["@arcships/vue-ui"],
    demoRoute: "/components",
    sections: [
      {
        id: "theme-density-attributes",
        title: "OfficeThemeProvider & Scoped Attributes",
        blocks: [
          {
            type: "p",
            text: "All CSS custom properties are scoped strictly inside `[data-office-theme]` containers, so they never interfere with your app's global theme classes, CSS resets, or Tailwind config. Wrap your document area with `<OfficeThemeProvider>`, or set the matching `data-*` attributes directly on a container element.",
          },
          {
            type: "table",
            headers: ["Attribute / Prop", "Allowed values", "Description"],
            rows: [
              [
                "`data-office-theme` / `theme`",
                "`\"light\" | \"dark\" | \"system\"`",
                "Controls light/dark mode; `system` follows `prefers-color-scheme` and writes the resolved value to `data-office-theme-resolved`",
              ],
              [
                "`data-office-density` / `density`",
                "`\"comfortable\" | \"compact\"`",
                "Adjusts control height and spacing (e.g. `--office-control-height`: `2.25rem` vs `2rem`) without changing colors",
              ],
              [
                "`data-office-app` / `app`",
                "`\"docx\" | \"xlsx\" | \"pptx\" | \"pdf\" | \"ofd\" | \"system\"`",
                "Switches `--office-app-accent`, `--office-app-accent-soft`, and `--office-app-accent-ring` to match the format",
              ],
              [
                "`data-office-reduce-motion` / `reduceMotion`",
                "`true | false`",
                "Sets animation durations to 0 and disables icon micro-interactions",
              ],
            ],
          },
          {
            type: "code",
            lang: "vue",
            title: "Use OfficeThemeProvider and useOfficeTheme()",
            code: `<script setup lang="ts">
import { ref } from "vue"
import { OfficeIcon, OfficeThemeProvider, useOfficeTheme } from "@arcships/vue-ui"

const theme = ref<"light" | "dark" | "system">("system")
const density = ref<"comfortable" | "compact">("comfortable")
const ctx = useOfficeTheme() // Readonly reactive state: theme / resolvedTheme / density / locale / isDark
</script>

<template>
  <OfficeThemeProvider :theme="theme" :density="density" app="docx" locale="en-US">
    <div class="office-surface">
      <OfficeIcon name="check" icon-style="line" />
      <span>Active theme: {{ ctx.resolvedTheme.value }}</span>
    </div>
  </OfficeThemeProvider>
</template>`,
          },
        ],
      },
      {
        id: "format-accents-hairlines",
        title: "Five Format Accents & 0.5px Hairline Tokens",
        blocks: [
          {
            type: "p",
            text: "In both light and dark modes, all five format accents meet WCAG AA contrast requirements. Toolbars, cards, paper sheets, popovers, and menus consistently use `--office-hairline: 0.5px` for crisp hairline borders.",
          },
          {
            type: "table",
            headers: ["Format (`data-office-app`)", "Light `--office-app-accent`", "Light soft `--office-app-accent-soft`", "Dark `--office-app-accent`"],
            rows: [
              ["DOCX (Blue)", "`#2463b8`", "`#e8f1fb`", "`#5b9cf0`"],
              ["XLSX / CSV (Green)", "`#2d7a47`", "`#e9f3ed`", "`#68bf86`"],
              ["PPTX (Red-Orange)", "`#b82e1a`", "`#fbeae5`", "`#ee6a54`"],
              ["PDF (Red)", "`#c82323`", "`#fdecec`", "`#f87171`"],
              ["OFD (Seal Red)", "`#b91c1c`", "`#fef2f2`", "`#f87171`"],
              ["System (Default Blue)", "`#2563eb`", "`#eff6ff`", "`#60a5fa`"],
            ],
          },
          {
            type: "table",
            headers: ["Surface token", "Light", "Dark", "Usage"],
            rows: [
              ["`--office-hairline`", "`0.5px`", "`0.5px`", "Hairline border (0.5px) and shadow ring width"],
              ["`--office-chrome-bg`", "`#f5f5f5`", "`#18191b`", "Top bar / Ribbon background"],
              ["`--office-canvas`", "`#e9ebee`", "`#26282c`", "Backdrop surrounding the document canvas"],
              ["`--office-panel-bg`", "`#f8f9fa`", "`#1c1e21`", "Navigation pane / Inspector background"],
              ["`--office-paper`", "`#ffffff`", "`#ffffff`", "Paper surface color (fixed white)"],
              ["`--office-shadow-card`", "`0 1px 4px rgb(0 0 0 / 5%), 0 0 0 0.5px rgb(0 0 0 / 9%)`", "`0 1px 4px rgb(0 0 0 / 35%), 0 0 0 0.5px rgb(255 255 255 / 11%)`", "Floating card shadow and hairline ring"],
              ["`--office-shadow-paper`", "`0 4px 20px rgb(0 0 0 / 10%), 0 0 0 0.5px rgb(0 0 0 / 9%)`", "`0 8px 28px rgb(0 0 0 / 50%), 0 0 0 0.5px rgb(255 255 255 / 12%)`", "Paper sheet shadow and hairline ring"],
            ],
          },
        ],
      },
      {
        id: "css-imports-overrides",
        title: "CSS Import Order & Brand Overrides",
        blocks: [
          {
            type: "p",
            text: "`@arcships/vue-ui/theme.css` already includes `tokens.css` along with the `light`, `dark`, and `system` variable sets. If you only need base light tokens, you can import `@arcships/vue-ui/tokens.css` on its own.",
          },
          {
            type: "code",
            lang: "ts",
            title: "Recommended import order (main.ts)",
            code: `// 1. Import shared UI and any format package styles you use
import "@arcships/vue-ui/style.css"
// 2. Import the full theme token sheet (already includes tokens.css)
import "@arcships/vue-ui/theme.css"
// 3. Import your application-level overrides last
import "./app-office-theme.css"`,
          },
          {
            type: "code",
            lang: "css",
            title: "Override fonts, radii, and format accents (app-office-theme.css)",
            code: `/* Override UI typography and radius strictly inside [data-office-theme] */
[data-office-theme] {
  --office-font-sans: "Inter", "Noto Sans SC", ui-sans-serif, system-ui, sans-serif;
  --office-font-mono: "JetBrains Mono", ui-monospace, monospace;
  --office-radius: 0.5rem;
}

/* Customize the accent color for a single format */
[data-office-theme][data-office-app="docx"] {
  --office-app-accent: #1d4ed8;
  --office-app-accent-soft: #eff6ff;
}`,
          },
          {
            type: "callout",
            variant: "tip",
            title: "Match your application typography",
            text: "Overriding `--office-font-sans` and `--office-font-mono` updates every toolbar, dialog, and form control to match your app. Document body content is unaffected and continues to render with its original embedded fonts.",
          },
        ],
      },
      {
        id: "office-icon-guide",
        title: "<OfficeIcon> Styles & Custom Icon Registration",
        blocks: [
          {
            type: "p",
            text: "`<OfficeIcon />` wraps `kubai-icons-vue@0.35.2` alongside 15 built-in office glyphs (such as `border-all`, `column-insert`, `row-insert-above`, `merge-cells`, `split-cells`, and `grid-off`). It supports `line`, `duotone`, and `layered` styles plus `hover` / `click` micro-animations (automatically disabled when `reduceMotion` is enabled).",
          },
          {
            type: "table",
            headers: ["`icon-style`", "Visual treatment", "Best used for"],
            rows: [
              ["`\"line\"` (default)", "Stroke outline (`strokeWidth: 2` by default; pass `1.65` for a lighter weight)", "Toolbar buttons, menu items, nav lists, and status icons"],
              ["`\"duotone\"`", "Primary stroke paired with a translucent fill", "Empty states, callouts, and form section headings"],
              ["`\"layered\"`", "Multi-layered colored fill", "File-type badges, entry cards, and search categories"],
            ],
          },
          {
            type: "code",
            lang: "vue",
            title: "Use <OfficeIcon> and register custom icons via provideOfficeIcons()",
            code: `<script setup lang="ts">
import { OfficeIcon, provideOfficeIcons } from "@arcships/vue-ui"
import BrandSealIcon from "./BrandSealIcon.vue"

// Register once on an ancestor, then reference by name in any descendant
provideOfficeIcons({
  "brand-seal": BrandSealIcon,
})
</script>

<template>
  <div class="icon-row">
    <OfficeIcon name="file-text" :size="18" icon-style="layered" trigger="hover" />
    <OfficeIcon name="merge-cells" :size="16" :stroke-width="1.65" />
    <OfficeIcon name="brand-seal" :size="18" />
    <!-- Or pass a component directly for one-off use -->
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
    title: "12 Public Packages & Exports Contract",
    enTitle: "12 Public Packages & Exports Contract",
    description:
      "Overview of all 12 public packages, the 50-entry exports contract, and Vite / TypeScript configuration tips.",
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
        title: "12 Public Packages at a Glance (v0.11.0)",
        blocks: [
          {
            type: "p",
            text: "All 12 public packages are released in lockstep at `0.11.0` (Apache-2.0) and split cleanly into headless cores, the Agent runtime, and Vue 3 component packages—install only what you need. The XLSX formula engine and 5-stage content sniffer are already bundled inside `@arcships/xlsx-core` and `@arcships/office-agent`, with no separate packages required.",
          },
          {
            type: "table",
            headers: ["Package", "Version", "Purpose", "Common import paths"],
            rows: [
              ["`@arcships/office-interaction`", "`0.11.0`", "Framework-agnostic cross-format reference contract, selection state machine, validation, serialization, chart geometry, and Agent session types", "`.`"],
              ["`@arcships/office-agent`", "`0.11.0`", "Headless browser/Node Agent runtime, 42 RPC / 27 MCP tools, multimodal LLM adapters, and 6 transports", "`.` / `./protocol` / `./transports`"],
              ["`@arcships/docx-core`", "`0.11.0`", "DOCX parser, layout engine, export Worker, WASM, Agent tools, and ODF text importer", "`./core` / `./runtime` / `./agent` / `./wasm-url` / `./worker`"],
              ["`@arcships/xlsx-core`", "`0.11.0`", "XLSX data model, styles/charts/pivots/slicers, bundled WASM formula engine, and verbatim `.xlsm` macro preservation", "`./core` / `./runtime` / `./agent` / `./wasm-url` / `./worker`"],
              ["`@arcships/pptx-core`", "`0.11.0`", "PPTX browser parser, playback/animation/transition engine, editable AST, and 22 Agent tools", "`.` / `./browser` / `./editor`"],
              ["`@arcships/ofd-core`", "`0.11.0`", "Pure-TS/browser GB/T 33190-2016 OFD and GB/T 38540 seal parser, editor, PDF exporter, and Agent session", "`.` / `./core` / `./agent`"],
              ["`@arcships/vue-docx`", "`0.11.0`", "Vue 3 `DocxViewer`, `DocxEditor`, `DocxDocumentSurface`, and `useDocxAgentSession`", "`.` / `./style.css`"],
              ["`@arcships/vue-xlsx`", "`0.11.0`", "Vue 3 `XlsxViewer`, `XlsxSheetSurface`, `useXlsxAgentSession`, and lazy chart/map/WebGL entry points", "`.` / `./chart` / `./map` / `./webgl` / `./style.css`"],
              ["`@arcships/vue-pptx`", "`0.11.0`", "Vue 3 `PptxViewer`, `PptxEditor`, `PptxStage`, presenter view, and `usePptxAgentSession`", "`.` / `./style.css`"],
              ["`@arcships/vue-pdf`", "`0.11.0`", "Vue 3 `PdfViewer`, `PdfEditor`, `PdfSurface`, PDFium WASM, and headless Agent session", "`.` / `./headless` / `./assets/pdfium.wasm` / `./style.css`"],
              ["`@arcships/vue-ofd`", "`0.11.0`", "Vue 3 `OfdViewer`, `OfdEditor`, `OfdPageCanvas`, and `useOfdAgentSession`", "`.` / `./style.css`"],
              ["`@arcships/vue-ui`", "`0.11.0`", "10 workflow Blocks, Design System v2 chrome, Reka primitives, theme tokens, and `<OfficeIcon>`", "`.` / `./style.css` / `./tokens.css` / `./theme.css`"],
            ],
          },
        ],
      },
      {
        id: "exact-exports-map",
        title: "All 50 Export Subpaths",
        blocks: [
          {
            type: "p",
            text: "The 50 subpaths below match each package's `package.json` `exports` field verbatim (including `./package.json`) and are kept stable under SemVer:",
          },
          {
            type: "table",
            headers: ["Package", "Public `exports` subpaths"],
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
        title: "Vite & TypeScript Configuration",
        blocks: [
          {
            type: "code",
            lang: "ts",
            title: "Load bundled Workers and WASM via public subpaths (Vite)",
            code: `import { createDocxRuntime } from "@arcships/docx-core/runtime"
import { bundledDocxWasmUrl } from "@arcships/docx-core/wasm-url"
import docxWorkerUrl from "@arcships/docx-core/worker?worker&url"

const runtime = createDocxRuntime({
  wasmUrl: bundledDocxWasmUrl,
  createWorker: () => new Worker(docxWorkerUrl, { type: "module" }),
})

// XLSX exposes the same @arcships/xlsx-core/wasm-url and @arcships/xlsx-core/worker entries
// Import the headless PDF session directly from @arcships/vue-pdf/headless (no Vue required)`,
          },
          {
            type: "code",
            lang: "ts",
            title: "Exclude WASM packages from Vite pre-bundling (vite.config.ts)",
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
              "**Use public subpaths only**: Never reach into package internals—import exclusively from the `exports` entries above so resolution works across Node.js ESM, Vite, Rspack, Webpack 5, and Rollup.",
              "**TypeScript resolution**: Set `moduleResolution` to `\"bundler\"` or `\"NodeNext\"` for complete subpath type inference.",
              "**Prefer bundled WASM & Workers**: Combining `bundledDocxWasmUrl` / `bundledXlsxWasmUrl` with `?worker&url` emits hashed asset URLs that update automatically on package upgrades.",
              "**Load chart/map/WebGL lazily**: Import `@arcships/vue-xlsx/chart`, `./map`, and `./webgl` only when needed to keep your initial bundle lean.",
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
    title: "Changelog & Migration Guide",
    enTitle: "Changelog & Migration Guide",
    description:
      "Key changes from v0.11.0 back to v0.8.0, upgrade steps, and the 0.x deprecation policy.",
    accent: "neutral",
    sections: [
      {
        id: "release-history",
        title: "Release History",
        blocks: [
          {
            type: "table",
            headers: ["Version", "Release date", "Public packages", "Highlights"],
            rows: [
              [
                "`v0.11.0`",
                "2026-12-28",
                "12",
                "Added `@arcships/office-agent` (42 RPC / 27 MCP / 6 transports / multimodal & four-class script governance); Design System v2 standardized on Kubai Icons (removed `@lucide/vue` and `@hugeicons/core-free-icons`); added `OfficeRibbon` / `OfficeNavPane` / `OfficeInspectorPane` / `OfficeSelectionOverlay`; major XLSX editing upgrades (sort/filter/pivot subtotals/row-column insert & chart fixes); DOCX context-menu selection preservation, CSS Custom Highlight, Teleport theme fix & horizontal ruler; PPTX/PDF/OFD interaction polish",
              ],
              [
                "`v0.10.0`",
                "2026-12-26",
                "11",
                "Added `@arcships/ofd-core` and `@arcships/vue-ofd`; 5-stage content sniffing supporting WPS/ET/DPS, legacy OLE2, ODF, RTF, MHTML, and Apple iWork preview PDF extraction; unified `OfficeEditableSession` across all five formats; DOCX post-reflow anchor re-resolution, OFD CA signature verification hook, and optional TTF PDF embedding",
              ],
              [
                "`v0.9.1`",
                "2026-12-03",
                "9",
                "Moved `@arcships/duke-sheets-wasm` private and bundled its artifacts directly into `@arcships/xlsx-core`; completed all 9 public packages for the 0.9.0 line",
              ],
              [
                "`v0.9.0`",
                "2026-12-03",
                "9",
                "Switched `/docx-editor` default to `inputSurface=\"mirror\"` static DOM container plus a single inline textarea; fixed XLSX duplicate first character and merged-cell editing/unmerging; added video playback in PPTX browse mode; added PDF search and Form Fill/Design toggle; removed default outer demo frame from Blocks (add `?demo=1` to enable)",
              ],
              [
                "`v0.8.1 / v0.8.0`",
                "2026-11-21",
                "9",
                "Added `FileSystem`, `SchemaBuilder`, `CsvViewer`, and chart geometry contracts; aligned Extend UI tokens, completed Reka primitives and shared chrome, strengthened WCAG AA contrast, and added multi-viewport visual regression checks",
              ],
            ],
          },
        ],
      },
      {
        id: "upgrade-steps",
        title: "Upgrading from v0.9.x / v0.10.x to v0.11.0",
        blocks: [
          {
            type: "ol",
            items: [
              "Bump every installed `@arcships/*` public package together to `0.11.0` so all versions stay aligned.",
              "If your `package.json` still lists `@arcships/duke-sheets-wasm` directly, remove it and import types and WASM entry points from `@arcships/xlsx-core`.",
              "Replace any direct `@lucide/vue` or `@hugeicons/core-free-icons` usage paired with Office components with `<OfficeIcon name=\"...\" />`, and register custom SVGs via `provideOfficeIcons()`.",
              "Check your entry file to confirm `@arcships/vue-ui/style.css` is imported before `@arcships/vue-ui/theme.css`, and set `data-office-theme` (plus `data-office-app` where appropriate) on your outer container.",
              "Install `@arcships/office-agent` to adopt the unified browser/Node Agent runtime or MCP layer; import headless PDF / OFD sessions directly from `@arcships/vue-pdf/headless` and `@arcships/ofd-core/agent`.",
              "If build scripts referenced internal package paths, update them to the official `exports` subpaths listed in [12 Public Packages & Exports Contract](/#/docs/packages).",
            ],
          },
          {
            type: "install",
            packages: [
              "@arcships/office-interaction@0.11.0",
              "@arcships/office-agent@0.11.0",
              "@arcships/vue-ui@0.11.0",
            ],
            title: "Upgrade shared core packages to v0.11.0",
          },
        ],
      },
      {
        id: "deprecation-policy",
        title: "0.x Backward Compatibility for Deprecated APIs",
        blocks: [
          {
            type: "callout",
            variant: "info",
            title: "Backward compatible throughout 0.x",
            text: "Every public API marked `@deprecated` (including legacy entries deprecated since `0.2.0`) remains available throughout the entire `0.x` line and will not be removed before `1.0.0`.",
          },
          {
            type: "ul",
            items: [
              "`HugeIcon` / `HugeIconData` (`@arcships/vue-ui`): retains its zero-dependency SVG renderer for legacy compatibility; use `<OfficeIcon name=\"...\" />` in new code.",
              "Legacy DOCX pagination helpers (`reconcilePageCountCandidateToTargetCountByScalingHeight`, `mergeTrailingPagesToTargetCount`): remain exported; prefer the measurement-driven `PaginationMeasurementLoop` in new code.",
              "Legacy global WASM config and low-level root-entry primitives: remain exported for smooth upgrades; prefer high-level components (`DocxViewer` / `DocxEditor`, etc.), instance-scoped runtimes (`create*Runtime`), and `./core` pure-data entries.",
              "Before any major release removes a deprecated API, release notes will include one-to-one migration examples.",
            ],
          },
        ],
      },
    ],
  },
]
