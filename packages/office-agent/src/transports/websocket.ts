import type { OfficeAgentBridge } from "../bridge"
import { createJsonRpcError, JSON_RPC_ERROR_CODES } from "../protocol"
import { createMcpHandler, type McpHandlerOptions } from "./mcp"

export interface WebSocketLike {
  readyState: number
  send(data: string): void
  close(code?: number, reason?: string): void
  addEventListener?(type: string, listener: (event: unknown) => void): void
  removeEventListener?(type: string, listener: (event: unknown) => void): void
  onopen?: ((event: unknown) => void) | null
  onmessage?: ((event: { data: unknown }) => void) | null
  onclose?: ((event: { code?: number; reason?: string }) => void) | null
  onerror?: ((event: unknown) => void) | null
}

export type WebSocketBridgeWireMode = "jsonrpc" | "mcp"
export type WebSocketBridgeState = "connecting" | "open" | "reconnecting" | "closed"

export interface WebSocketBridgeOptions {
  url: string
  protocols?: string | string[]
  mode?: WebSocketBridgeWireMode
  authToken?: string
  reconnect?: boolean
  reconnectInitialDelayMs?: number
  reconnectMaxDelayMs?: number
  reconnectMaxAttempts?: number
  webSocketFactory?: (url: string, protocols?: string | string[]) => WebSocketLike
  mcpOptions?: McpHandlerOptions
  onOpen?: () => void
  onClose?: (event: { code?: number; reason?: string }) => void
  onError?: (error: unknown) => void
  onStateChange?: (state: WebSocketBridgeState) => void
}

export interface WebSocketBridgeConnection {
  readonly state: WebSocketBridgeState
  readonly attempts: number
  close(): void
}

const WS_OPEN = 1

function defaultWebSocketFactory(url: string, protocols?: string | string[]): WebSocketLike {
  const Ctor = (globalThis as { WebSocket?: new (url: string, protocols?: string | string[]) => WebSocketLike }).WebSocket
  if (typeof Ctor !== "function") {
    throw new Error("WebSocket is not available in this runtime. Pass webSocketFactory in options.")
  }
  return protocols !== undefined ? new Ctor(url, protocols) : new Ctor(url)
}

/**
 * Reverse-tunnel WebSocket bridge client connecting a browser Office Agent
 * runtime to a remote orchestrator / desktop daemon over `"jsonrpc"` or `"mcp"`.
 */
export function connectWebSocketBridge(
  bridge: OfficeAgentBridge,
  options: WebSocketBridgeOptions,
): WebSocketBridgeConnection {
  const mode: WebSocketBridgeWireMode = options.mode ?? "jsonrpc"
  const mcpHandler = mode === "mcp" ? createMcpHandler(bridge, options.mcpOptions) : undefined
  const factory = options.webSocketFactory ?? defaultWebSocketFactory
  const reconnectEnabled = options.reconnect !== false
  const initialDelay = options.reconnectInitialDelayMs ?? 250
  const maxDelay = options.reconnectMaxDelayMs ?? 10_000
  const maxAttempts = options.reconnectMaxAttempts ?? Infinity

  let state: WebSocketBridgeState = "connecting"
  let attempts = 0
  let closedByUser = false
  let socket: WebSocketLike | undefined
  let reconnectTimer: ReturnType<typeof setTimeout> | undefined

  function setState(next: WebSocketBridgeState): void {
    if (state === next) return
    state = next
    options.onStateChange?.(next)
  }

  function clearReconnectTimer(): void {
    if (reconnectTimer !== undefined) {
      clearTimeout(reconnectTimer)
      reconnectTimer = undefined
    }
  }

  function scheduleReconnect(): void {
    if (closedByUser || !reconnectEnabled) {
      setState("closed")
      return
    }
    if (attempts >= maxAttempts) {
      setState("closed")
      return
    }
    const delay = Math.min(maxDelay, initialDelay * Math.pow(2, attempts))
    attempts += 1
    setState("reconnecting")
    reconnectTimer = setTimeout(() => {
      reconnectTimer = undefined
      if (!closedByUser) openSocket()
    }, delay)
  }

  async function handleRawMessage(rawData: unknown): Promise<void> {
    if (!socket || socket.readyState !== WS_OPEN) return
    let parsed: unknown
    if (typeof rawData === "string") {
      try {
        parsed = JSON.parse(rawData)
      } catch {
        socket.send(
          JSON.stringify(
            createJsonRpcError(null, JSON_RPC_ERROR_CODES.PARSE_ERROR, "Failed to parse JSON-RPC message."),
          ),
        )
        return
      }
    } else if (rawData && typeof rawData === "object") {
      parsed = rawData
    } else {
      return
    }

    const response =
      mode === "mcp" && mcpHandler
        ? await mcpHandler.handleRequest(parsed)
        : await bridge.handleRpc(parsed)

    if (socket && socket.readyState === WS_OPEN) {
      socket.send(JSON.stringify(response))
    }
  }

  function openSocket(): void {
    if (closedByUser) return
    setState(attempts === 0 ? "connecting" : "reconnecting")
    const ws = factory(options.url, options.protocols)
    socket = ws

    const onOpen = () => {
      if (socket !== ws || closedByUser) return
      attempts = 0
      setState("open")
      if (options.authToken) {
        ws.send(JSON.stringify({ type: "auth", token: options.authToken }))
      }
      options.onOpen?.()
    }

    const onMessage = (event: unknown) => {
      if (socket !== ws || closedByUser) return
      const data = event && typeof event === "object" && "data" in event ? (event as { data: unknown }).data : undefined
      void handleRawMessage(data)
    }

    const onClose = (event: unknown) => {
      if (socket !== ws) return
      const closeInfo =
        event && typeof event === "object"
          ? {
              code: (event as { code?: number }).code,
              reason: (event as { reason?: string }).reason,
            }
          : {}
      options.onClose?.(closeInfo)
      if (!closedByUser) {
        scheduleReconnect()
      } else {
        setState("closed")
      }
    }

    const onError = (event: unknown) => {
      if (socket !== ws || closedByUser) return
      options.onError?.(event)
    }

    if (typeof ws.addEventListener === "function") {
      ws.addEventListener("open", onOpen)
      ws.addEventListener("message", onMessage)
      ws.addEventListener("close", onClose)
      ws.addEventListener("error", onError)
    } else {
      ws.onopen = onOpen
      ws.onmessage = onMessage
      ws.onclose = onClose
      ws.onerror = onError
    }
  }

  openSocket()

  return {
    get state() {
      return state
    },
    get attempts() {
      return attempts
    },
    close() {
      if (closedByUser) return
      closedByUser = true
      clearReconnectTimer()
      setState("closed")
      if (socket) {
        try {
          socket.close(1000, "closed by client")
        } catch {
          // Ignore close errors.
        }
        socket = undefined
      }
    },
  }
}
