import type { OfficeAgentTransactionResult } from "@arcships/office-interaction"
import type { OfficeAgentBridge, OfficeAgentToolWithSession } from "../bridge"
import {
  extractMediaBlockFromResult,
  formatNamespacedToolName,
  parseNamespacedToolName,
  stripLargeBase64FromValue,
} from "../llm-adapters"
import {
  createJsonRpcError,
  createJsonRpcSuccess,
  isJsonRpcRequest,
  JSON_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_METHODS,
  OfficeAgentError,
  type McpContentBlock,
  type McpJsonRpcRequest,
  type McpJsonRpcResponse,
  type McpResource,
  type McpResourceContent,
  type McpToolCallResult,
  type McpToolDefinition,
  type OfficeAgentEvent,
} from "../protocol"

export interface McpHandlerOptions {
  serverName?: string
  serverVersion?: string
  protocolVersion?: string
  separator?: string
  resourceScheme?: string
  includeBuiltInTools?: boolean
}

export interface McpHandler {
  handleRequest(request: McpJsonRpcRequest | unknown): Promise<McpJsonRpcResponse>
  listTools(): Promise<McpToolDefinition[]>
  listResources(): Promise<McpResource[]>
}

const DEFAULT_PROTOCOL_VERSION = "2025-03-26"
const DEFAULT_SERVER_NAME = "@arcships/office-agent"
const DEFAULT_SERVER_VERSION = "0.10.0"
const DEFAULT_SEPARATOR = "__"
const DEFAULT_SCHEME = "office"

function serializeMultimodalResult(raw: unknown, isError = false): McpToolCallResult {
  const media = extractMediaBlockFromResult(raw)
  if (media) {
    const compactMeta = stripLargeBase64FromValue(raw, { stripNativeMedia: true })
    const content: McpContentBlock[] = [
      { type: "text", text: JSON.stringify(compactMeta ?? {}) },
      { type: media.type, data: media.data, mimeType: media.mimeType },
    ]
    return {
      content,
      isError,
      structuredContent: compactMeta,
    }
  }
  const sanitized = stripLargeBase64FromValue(raw, { stripNativeMedia: false })
  return {
    content: [{ type: "text", text: JSON.stringify(sanitized ?? null) }],
    isError,
    structuredContent: sanitized,
  }
}

function serializeToolResult(result: OfficeAgentTransactionResult): McpToolCallResult {
  const isError =
    (!result.applied && result.results.some((entry) => !entry.ok)) ||
    result.errorCode !== undefined
  // Check if a single-call tool result returned native image/audio media
  if (result.results.length === 1 && result.results[0]?.ok) {
    const inner = result.results[0].data
    const innerMedia = extractMediaBlockFromResult(inner)
    if (innerMedia) {
      const compactOuter = stripLargeBase64FromValue(result, { stripNativeMedia: true })
      return {
        content: [
          { type: "text", text: JSON.stringify(compactOuter) },
          { type: innerMedia.type, data: innerMedia.data, mimeType: innerMedia.mimeType },
        ],
        isError,
        structuredContent: compactOuter,
      }
    }
  }
  return serializeMultimodalResult(result, isError)
}

const BUILTIN_RPC_METHOD_SET = new Set<string>(OFFICE_AGENT_RPC_METHODS)

const BUILTIN_MCP_RPC_METHODS = new Set<string>([
  "office/createDocument",
  "office/mergeTemplate",
  "office/extractContent",
  "office/query",
  "office/get",
  "office/mutate",
  "office/batch",
  "office/rawGet",
  "office/rawSet",
  "office/rawListParts",
  "office/validate",
  "office/capturePreview",
  "office/describe",
  // v2 RPCs
  "office/getCapabilities",
  "office/listMedia",
  "office/inspectMedia",
  "office/extractMedia",
  "office/replaceMedia",
  "office/updateMediaPlayback",
  "office/sampleMedia",
  "office/readMedia",
  "office/listScripts",
  "office/readScript",
  "office/stripScripts",
  "office/inspectTimeline",
  "office/updateTimeline",
  "office/runBatchScript",
])

function builtInMcpToolDefinitions(): McpToolDefinition[] {
  const methods = OFFICE_AGENT_RPC_METHODS.filter((m) => BUILTIN_MCP_RPC_METHODS.has(m))
  return methods.map((method) => ({
    name: method.replace("/", "_"),
    description: `Built-in Office Agent RPC: ${method}`,
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: true,
    },
    annotations: {
      rpcMethod: method,
      builtIn: true,
    },
  }))
}

function resolveBuiltInRpcMethod(name: string): string | undefined {
  if (BUILTIN_RPC_METHOD_SET.has(name)) return name
  if (name.startsWith("office_")) {
    const candidate = `office/${name.slice("office_".length)}`
    if (BUILTIN_RPC_METHOD_SET.has(candidate)) return candidate
  }
  return undefined
}

export function createMcpHandler(
  bridge: OfficeAgentBridge,
  options: McpHandlerOptions = {},
): McpHandler {
  const serverName = options.serverName ?? DEFAULT_SERVER_NAME
  const serverVersion = options.serverVersion ?? DEFAULT_SERVER_VERSION
  const protocolVersion = options.protocolVersion ?? DEFAULT_PROTOCOL_VERSION
  const separator = options.separator ?? DEFAULT_SEPARATOR
  const scheme = options.resourceScheme ?? DEFAULT_SCHEME
  const includeBuiltInTools = options.includeBuiltInTools === true

  async function listTools(): Promise<McpToolDefinition[]> {
    const response = await bridge.invoke<{ tools: OfficeAgentToolWithSession[] }>("office/listTools")
    const sessionTools: McpToolDefinition[] = response.tools.map((tool) => ({
      name: formatNamespacedToolName(tool.name, tool.sessionId, separator),
      description: `[${tool.format}:${tool.sessionId}] ${tool.description}`,
      inputSchema: {
        type: "object",
        properties: tool.parameters.properties,
        ...(tool.parameters.required ? { required: tool.parameters.required } : {}),
        ...(tool.parameters.additionalProperties !== undefined
          ? { additionalProperties: tool.parameters.additionalProperties }
          : {}),
      },
      annotations: {
        readOnlyHint: Boolean(tool.readOnly),
        sessionId: tool.sessionId,
        format: tool.format,
        toolName: tool.name,
      },
    }))
    return includeBuiltInTools ? [...sessionTools, ...builtInMcpToolDefinitions()] : sessionTools
  }

  async function listResources(): Promise<McpResource[]> {
    const { sessions } = await bridge.invoke<{ sessions: Array<{ sessionId: string; format: string; fileName?: string }> }>("office/listSessions")
    const resources: McpResource[] = []
    for (const session of sessions) {
      const encodedId = encodeURIComponent(session.sessionId)
      const label = session.fileName ?? `${session.format}:${session.sessionId}`
      resources.push(
        {
          uri: `${scheme}://sessions/${encodedId}/summary`,
          name: `${label} (summary)`,
          description: `Session summary metadata for ${session.sessionId}`,
          mimeType: "application/json",
        },
        {
          uri: `${scheme}://sessions/${encodedId}/state`,
          name: `${label} (state)`,
          description: `Live editable state and pending proposals for ${session.sessionId}`,
          mimeType: "application/json",
        },
        {
          uri: `${scheme}://sessions/${encodedId}/tools`,
          name: `${label} (tools)`,
          description: `Available agent tools for ${session.sessionId}`,
          mimeType: "application/json",
        },
      )
    }
    return resources
  }

  async function readResource(uri: string): Promise<McpResourceContent> {
    const prefix = `${scheme}://sessions/`
    if (!uri.startsWith(prefix)) {
      throw new OfficeAgentError("INVALID_PARAMS", `Unsupported resource URI: "${uri}".`)
    }
    const rest = uri.slice(prefix.length)
    const slash = rest.indexOf("/")
    if (slash <= 0) {
      throw new OfficeAgentError("INVALID_PARAMS", `Malformed resource URI: "${uri}".`)
    }
    const sessionId = decodeURIComponent(rest.slice(0, slash))
    const leaf = rest.slice(slash + 1)

    if (leaf === "summary") {
      const session = bridge.runtime.requireSession(sessionId)
      return {
        uri,
        mimeType: "application/json",
        text: JSON.stringify(session.getSummary()),
      }
    }
    if (leaf === "state") {
      const data = await bridge.invoke("office/getState", { sessionId })
      return {
        uri,
        mimeType: "application/json",
        text: JSON.stringify(data),
      }
    }
    if (leaf === "tools") {
      const data = await bridge.invoke("office/listTools", { sessionId })
      return {
        uri,
        mimeType: "application/json",
        text: JSON.stringify(data),
      }
    }
    throw new OfficeAgentError("INVALID_PARAMS", `Unknown resource "${leaf}" in URI "${uri}".`)
  }

  async function handleRequest(raw: McpJsonRpcRequest | unknown): Promise<McpJsonRpcResponse> {
    if (!isJsonRpcRequest(raw)) {
      const id =
        raw && typeof raw === "object" && "id" in raw
          ? ((raw as { id?: unknown }).id as string | number | null | undefined) ?? null
          : null
      return createJsonRpcError(id, JSON_RPC_ERROR_CODES.INVALID_REQUEST, "Invalid MCP JSON-RPC 2.0 request.")
    }
    const id = raw.id ?? null

    try {
      switch (raw.method) {
        case "initialize":
          return createJsonRpcSuccess(id, {
            protocolVersion,
            capabilities: {
              tools: { listChanged: true },
              resources: { listChanged: true },
            },
            serverInfo: {
              name: serverName,
              version: serverVersion,
            },
          })

        case "notifications/initialized":
          return createJsonRpcSuccess(id, {})

        case "ping":
          return createJsonRpcSuccess(id, {})

        case "tools/list": {
          const tools = await listTools()
          return createJsonRpcSuccess(id, { tools })
        }

        case "tools/call": {
          const params =
            raw.params && typeof raw.params === "object" && !Array.isArray(raw.params)
              ? (raw.params as Record<string, unknown>)
              : undefined
          const rawName = typeof params?.name === "string" ? params.name : ""
          if (!rawName) {
            throw new OfficeAgentError("INVALID_PARAMS", 'tools/call requires a non-empty "name".')
          }
          const rawArgs =
            params?.arguments && typeof params.arguments === "object" && !Array.isArray(params.arguments)
              ? (params.arguments as Readonly<Record<string, unknown>>)
              : {}

          const builtInMethod = resolveBuiltInRpcMethod(rawName)
          if (builtInMethod) {
            const rpcResult = await bridge.invoke(builtInMethod, rawArgs)
            return createJsonRpcSuccess(id, serializeMultimodalResult(rpcResult, false))
          }

          const parsed = parseNamespacedToolName(rawName, separator)
          let sessionId = parsed.sessionId
          let toolName = parsed.tool
          if (!sessionId || !bridge.runtime.getSession(sessionId)) {
            const sessions = bridge.runtime.listSessions()
            if (sessions.length === 1) {
              sessionId = sessions[0]!.sessionId
              toolName = parsed.sessionId === sessionId ? parsed.tool : rawName
            } else {
              throw new OfficeAgentError(
                "SESSION_NOT_FOUND",
                `Unable to resolve session for MCP tool "${rawName}".`,
              )
            }
          }

          const result = await bridge.invoke<OfficeAgentTransactionResult>("office/callTool", {
            sessionId,
            tool: toolName,
            args: rawArgs,
            ...(typeof params?._mode === "string" ? { mode: params._mode } : {}),
            ...(typeof params?._expectedRevision === "string"
              ? { expectedRevision: params._expectedRevision }
              : {}),
          })
          return createJsonRpcSuccess(id, serializeToolResult(result))
        }

        case "resources/list": {
          const resources = await listResources()
          return createJsonRpcSuccess(id, { resources })
        }

        case "resources/read": {
          const params =
            raw.params && typeof raw.params === "object" && !Array.isArray(raw.params)
              ? (raw.params as Record<string, unknown>)
              : undefined
          const uri = typeof params?.uri === "string" ? params.uri : ""
          if (!uri) {
            throw new OfficeAgentError("INVALID_PARAMS", 'resources/read requires a non-empty "uri".')
          }
          const content = await readResource(uri)
          return createJsonRpcSuccess(id, { contents: [content] })
        }

        default:
          return createJsonRpcError(id, JSON_RPC_ERROR_CODES.METHOD_NOT_FOUND, `Method not found: "${raw.method}".`)
      }
    } catch (error) {
      if (error instanceof OfficeAgentError) {
        return createJsonRpcError(id, error.rpcCode, error.message, {
          errorCode: error.code,
        })
      }
      const message = error instanceof Error ? error.message : String(error)
      return createJsonRpcError(id, JSON_RPC_ERROR_CODES.INTERNAL_ERROR, message)
    }
  }

  return {
    handleRequest,
    listTools,
    listResources,
  }
}

export interface WebMcpToolRegistration {
  name: string
  description: string
  inputSchema: McpToolDefinition["inputSchema"]
  execute: (args: Record<string, unknown>) => Promise<McpToolCallResult>
  annotations?: Readonly<Record<string, unknown>>
}

export interface WebMcpModelContextLike {
  registerTool?: (tool: WebMcpToolRegistration) => void | (() => void) | Promise<void | (() => void)>
  unregisterTool?: (name: string) => void | Promise<void>
  provideContext?: (context: { tools: WebMcpToolRegistration[] }) => void | Promise<void>
}

export interface RegisterWebMcpToolsOptions {
  modelContext?: WebMcpModelContextLike
  separator?: string
  onSync?: (count: number) => void
}

export interface WebMcpRegistrationHandle {
  readonly supported: boolean
  readonly registeredCount: number
  sync(): Promise<number>
  dispose(): void
}

const LIFECYCLE_SYNC_EVENTS = new Set<OfficeAgentEvent["type"]>([
  "session:opened",
  "session:attached",
  "session:detached",
  "session:closed",
])

/**
 * Registers active Office Agent tools with the browser WebMCP API
 * (`navigator.modelContext`) when available, auto-syncing on session lifecycle
 * events and cleaning up cleanly on `dispose()`.
 */
export function registerWebMcpTools(
  bridge: OfficeAgentBridge,
  options: RegisterWebMcpToolsOptions = {},
): WebMcpRegistrationHandle {
  const modelContext =
    options.modelContext ??
    (globalThis as { navigator?: { modelContext?: WebMcpModelContextLike } }).navigator?.modelContext

  if (
    !modelContext ||
    (typeof modelContext.registerTool !== "function" && typeof modelContext.provideContext !== "function")
  ) {
    return {
      supported: false,
      registeredCount: 0,
      async sync() {
        return 0
      },
      dispose() {},
    }
  }

  const separator = options.separator ?? DEFAULT_SEPARATOR
  const activeRegistrations = new Map<string, (() => void) | undefined>()
  let currentCount = 0
  let disposed = false
  let syncing = Promise.resolve(0)

  async function buildRegistrations(): Promise<WebMcpToolRegistration[]> {
    const response = await bridge.invoke<{ tools: OfficeAgentToolWithSession[] }>("office/listTools")
    return response.tools.map((tool) => {
      const namespaced = formatNamespacedToolName(tool.name, tool.sessionId, separator)
      return {
        name: namespaced,
        description: `[${tool.format}:${tool.sessionId}] ${tool.description}`,
        inputSchema: {
          type: "object",
          properties: tool.parameters.properties,
          ...(tool.parameters.required ? { required: tool.parameters.required } : {}),
          ...(tool.parameters.additionalProperties !== undefined
            ? { additionalProperties: tool.parameters.additionalProperties }
            : {}),
        },
        annotations: {
          readOnlyHint: Boolean(tool.readOnly),
          sessionId: tool.sessionId,
          format: tool.format,
        },
        async execute(args: Record<string, unknown>) {
          const result = await bridge.invoke<OfficeAgentTransactionResult>("office/callTool", {
            sessionId: tool.sessionId,
            tool: tool.name,
            args: args ?? {},
          })
          return serializeToolResult(result)
        },
      }
    })
  }

  function clearCurrent(): void {
    for (const [name, unregister] of activeRegistrations) {
      try {
        if (typeof unregister === "function") {
          unregister()
        } else if (typeof modelContext?.unregisterTool === "function") {
          void modelContext.unregisterTool(name)
        }
      } catch {
        // Ignore teardown failures from host modelContext.
      }
    }
    activeRegistrations.clear()
    currentCount = 0
  }

  async function performSync(): Promise<number> {
    if (disposed || !modelContext) return 0
    const tools = await buildRegistrations()
    if (disposed) return 0

    if (typeof modelContext.registerTool === "function") {
      clearCurrent()
      for (const tool of tools) {
        const ret = await modelContext.registerTool(tool)
        if (disposed) {
          if (typeof ret === "function") ret()
          else if (typeof modelContext.unregisterTool === "function") void modelContext.unregisterTool(tool.name)
          return 0
        }
        activeRegistrations.set(tool.name, typeof ret === "function" ? ret : undefined)
      }
      currentCount = activeRegistrations.size
    } else if (typeof modelContext.provideContext === "function") {
      await modelContext.provideContext({ tools })
      currentCount = tools.length
    }

    options.onSync?.(currentCount)
    return currentCount
  }

  function sync(): Promise<number> {
    const next = syncing.then(performSync, performSync)
    syncing = next.then(
      (count) => count,
      () => 0,
    )
    return next
  }

  const unsubscribe = bridge.subscribeEvents((event) => {
    if (LIFECYCLE_SYNC_EVENTS.has(event.type)) {
      void sync()
    }
  })

  // Kick off initial registration asynchronously.
  void sync()

  return {
    supported: true,
    get registeredCount() {
      return currentCount
    },
    sync,
    dispose() {
      if (disposed) return
      disposed = true
      unsubscribe()
      if (typeof modelContext.registerTool === "function") {
        clearCurrent()
      } else if (typeof modelContext.provideContext === "function") {
        try {
          void modelContext.provideContext({ tools: [] })
        } catch {
          // Ignore teardown failures.
        }
        currentCount = 0
      }
    },
  }
}
