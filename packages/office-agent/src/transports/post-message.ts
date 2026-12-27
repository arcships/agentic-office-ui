import type { OfficeAgentBridge } from "../bridge"
import {
  createJsonRpcError,
  isJsonRpcRequest,
  isJsonRpcResponse,
  JSON_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_ERROR_CODES,
  OfficeAgentError,
  rpcCodeToOfficeErrorCode,
  type JsonRpcResponse,
  type OfficeAgentRpcMethod,
} from "../protocol"

const DEFAULT_CHANNEL = "agentic-office"
const DEFAULT_TIMEOUT_MS = 30_000

interface PostMessageEnvelope {
  __agenticOffice: true
  channel: string
  kind: "request" | "response"
  authToken?: string
  payload: unknown
}

export interface WindowLike {
  addEventListener(type: "message", listener: (event: MessageEventLike) => void): void
  removeEventListener(type: "message", listener: (event: MessageEventLike) => void): void
}

export interface MessageEventLike {
  origin: string
  data: unknown
  source?: {
    postMessage(message: unknown, targetOrigin: string, transfer?: Transferable[]): void
  } | null
}

export interface MessagePortLike {
  start?(): void
  postMessage(message: unknown, transfer?: Transferable[]): void
  addEventListener(type: "message", listener: (event: { data: unknown }) => void): void
  removeEventListener(type: "message", listener: (event: { data: unknown }) => void): void
}

export interface WindowMessageBridgeOptions {
  allowedOrigins: readonly string[]
  allowWildcardOrigin?: boolean
  channel?: string
  authToken?: string
  windowObject?: WindowLike
  onRejectedOrigin?: (origin: string) => void
}

export interface MessagePortBridgeOptions {
  channel?: string
  authToken?: string
}

export interface MessagePortClientOptions {
  channel?: string
  authToken?: string
  timeoutMs?: number
}

export interface TransportHandle {
  dispose(): void
}

export interface OfficeRpcClient {
  invoke<TResult = unknown>(method: OfficeAgentRpcMethod | string, params?: unknown): Promise<TResult>
  request<TResult = unknown>(method: OfficeAgentRpcMethod | string, params?: unknown): Promise<JsonRpcResponse<TResult>>
  dispose(): void
}

function isEnvelope(value: unknown, channel: string): value is PostMessageEnvelope {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false
  const record = value as Record<string, unknown>
  return (
    record.__agenticOffice === true &&
    record.channel === channel &&
    (record.kind === "request" || record.kind === "response") &&
    "payload" in record
  )
}

/**
 * Recursively collects unique standalone `ArrayBuffer`s from `Uint8Array` or
 * `ArrayBuffer` values so binary payloads transfer zero-copy via `postMessage`.
 * Subviews of shared buffers are cloned to avoid detaching unrelated memory.
 */
export function collectTransferables(value: unknown): { value: unknown; transfer: Transferable[] } {
  const seenBuffers = new Set<ArrayBuffer>()
  const transfer: Transferable[] = []
  const seenObjects = new WeakSet<object>()

  function walk(node: unknown): unknown {
    if (node instanceof ArrayBuffer) {
      if (!seenBuffers.has(node)) {
        seenBuffers.add(node)
        transfer.push(node)
      }
      return node
    }
    if (node instanceof Uint8Array) {
      if (
        node.byteOffset === 0 &&
        node.byteLength === node.buffer.byteLength &&
        node.buffer instanceof ArrayBuffer
      ) {
        if (!seenBuffers.has(node.buffer)) {
          seenBuffers.add(node.buffer)
          transfer.push(node.buffer)
        }
        return node
      }
      const copy = new Uint8Array(new ArrayBuffer(node.byteLength))
      copy.set(node)
      seenBuffers.add(copy.buffer)
      transfer.push(copy.buffer)
      return copy
    }
    if (!node || typeof node !== "object") {
      return node
    }
    if (seenObjects.has(node)) {
      return node
    }
    seenObjects.add(node)
    if (Array.isArray(node)) {
      return node.map((item) => walk(item))
    }
    const proto = Object.getPrototypeOf(node)
    if (proto !== Object.prototype && proto !== null) {
      return node
    }
    const out: Record<string, unknown> = {}
    for (const [key, entry] of Object.entries(node as Record<string, unknown>)) {
      out[key] = walk(entry)
    }
    return out
  }

  return {
    value: walk(value),
    transfer,
  }
}

function isOriginAllowed(
  origin: string,
  allowedOrigins: readonly string[],
  allowWildcardOrigin: boolean,
): boolean {
  if (allowWildcardOrigin) return true
  return allowedOrigins.includes(origin)
}

/**
 * Attaches a strict origin-checked `window.postMessage` bridge for iframe /
 * popup hosts, using zero-copy `Transferable ArrayBuffer` payloads for binary
 * `Uint8Array` / `ArrayBuffer` fields.
 */
export function attachWindowMessageBridge(
  bridge: OfficeAgentBridge,
  options: WindowMessageBridgeOptions,
): TransportHandle {
  const allowWildcardOrigin = options.allowWildcardOrigin === true
  const allowedOrigins = Array.isArray(options.allowedOrigins) ? [...options.allowedOrigins] : []
  if (!allowWildcardOrigin && allowedOrigins.length === 0) {
    throw new TypeError(
      "attachWindowMessageBridge requires a non-empty allowedOrigins list (or explicit allowWildcardOrigin: true).",
    )
  }
  if (!allowWildcardOrigin && allowedOrigins.includes("*")) {
    throw new TypeError(
      'Wildcard "*" is not permitted in allowedOrigins unless allowWildcardOrigin: true is explicitly set.',
    )
  }

  const targetWindow = options.windowObject ?? (globalThis as unknown as WindowLike)
  if (!targetWindow || typeof targetWindow.addEventListener !== "function") {
    throw new Error("No window-like target is available for attachWindowMessageBridge.")
  }
  const channel = options.channel ?? DEFAULT_CHANNEL

  const onMessage = async (event: MessageEventLike) => {
    if (!isOriginAllowed(event.origin, allowedOrigins, allowWildcardOrigin)) {
      options.onRejectedOrigin?.(event.origin)
      return
    }
    if (!isEnvelope(event.data, channel) || event.data.kind !== "request") {
      return
    }
    const envelope = event.data
    const req = envelope.payload
    const replyTarget = event.source
    const replyOrigin = event.origin !== "null" ? event.origin : (allowWildcardOrigin ? "*" : "")
    if (!replyTarget || typeof replyTarget.postMessage !== "function" || !replyOrigin) {
      return
    }

    if (options.authToken && envelope.authToken !== options.authToken) {
      const id = isJsonRpcRequest(req) ? req.id : null
      replyTarget.postMessage(
        {
          __agenticOffice: true,
          channel,
          kind: "response",
          payload: createJsonRpcError(
            id,
            OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED,
            "Unauthorized postMessage request: invalid or missing authToken.",
            { errorCode: "POLICY_DENIED" },
          ),
        } satisfies PostMessageEnvelope,
        replyOrigin,
      )
      return
    }

    const response = await bridge.handleRpc(req)
    const prepared = collectTransferables({
      __agenticOffice: true,
      channel,
      kind: "response",
      payload: response,
    } satisfies PostMessageEnvelope)
    replyTarget.postMessage(prepared.value, replyOrigin, prepared.transfer)
  }

  targetWindow.addEventListener("message", onMessage)
  return {
    dispose() {
      targetWindow.removeEventListener("message", onMessage)
    },
  }
}

/**
 * Attaches an Office Agent bridge to a `MessagePort` (Web Worker, iframe
 * channel, or Node `MessageChannel`), transferring `ArrayBuffer`s zero-copy.
 */
export function attachMessagePortBridge(
  bridge: OfficeAgentBridge,
  port: MessagePortLike,
  options: MessagePortBridgeOptions = {},
): TransportHandle {
  const channel = options.channel ?? DEFAULT_CHANNEL

  const onMessage = async (event: { data: unknown }) => {
    if (!isEnvelope(event.data, channel) || event.data.kind !== "request") {
      return
    }
    const envelope = event.data
    const req = envelope.payload

    if (options.authToken && envelope.authToken !== options.authToken) {
      const id = isJsonRpcRequest(req) ? req.id : null
      port.postMessage({
        __agenticOffice: true,
        channel,
        kind: "response",
        payload: createJsonRpcError(
          id,
          OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED,
          "Unauthorized MessagePort request: invalid or missing authToken.",
          { errorCode: "POLICY_DENIED" },
        ),
      } satisfies PostMessageEnvelope)
      return
    }

    const response = await bridge.handleRpc(req)
    const prepared = collectTransferables({
      __agenticOffice: true,
      channel,
      kind: "response",
      payload: response,
    } satisfies PostMessageEnvelope)
    port.postMessage(prepared.value, prepared.transfer)
  }

  port.addEventListener("message", onMessage)
  port.start?.()
  return {
    dispose() {
      port.removeEventListener("message", onMessage)
    },
  }
}

/**
 * Creates a typed RPC client communicating over a `MessagePort` with zero-copy
 * `Transferable ArrayBuffer` binary payloads.
 */
export function createMessagePortClient(
  port: MessagePortLike,
  options: MessagePortClientOptions = {},
): OfficeRpcClient {
  const channel = options.channel ?? DEFAULT_CHANNEL
  const timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS
  let seq = 0
  let disposed = false

  const pending = new Map<
    string,
    {
      resolve: (response: JsonRpcResponse) => void
      timer?: ReturnType<typeof setTimeout>
    }
  >()

  const onMessage = (event: { data: unknown }) => {
    if (!isEnvelope(event.data, channel) || event.data.kind !== "response") {
      return
    }
    const payload = event.data.payload
    if (!isJsonRpcResponse(payload)) return
    const key = String(payload.id)
    const entry = pending.get(key)
    if (!entry) return
    pending.delete(key)
    if (entry.timer !== undefined) clearTimeout(entry.timer)
    entry.resolve(payload)
  }

  port.addEventListener("message", onMessage)
  port.start?.()

  function request<TResult = unknown>(
    method: OfficeAgentRpcMethod | string,
    params?: unknown,
  ): Promise<JsonRpcResponse<TResult>> {
    if (disposed) {
      return Promise.resolve(
        createJsonRpcError(null, JSON_RPC_ERROR_CODES.INTERNAL_ERROR, "MessagePort client is disposed."),
      )
    }
    seq += 1
    const id = `mp_${seq}`
    const rpcReq = {
      jsonrpc: "2.0" as const,
      id,
      method,
      ...(params !== undefined ? { params } : {}),
    }

    return new Promise<JsonRpcResponse<TResult>>((resolve) => {
      const timer =
        timeoutMs > 0
          ? setTimeout(() => {
              pending.delete(id)
              resolve(
                createJsonRpcError(
                  id,
                  OFFICE_AGENT_RPC_ERROR_CODES.ABORTED,
                  `MessagePort RPC request "${method}" timed out after ${timeoutMs}ms.`,
                ),
              )
            }, timeoutMs)
          : undefined
      pending.set(id, {
        resolve: resolve as (response: JsonRpcResponse) => void,
        timer,
      })

      const prepared = collectTransferables({
        __agenticOffice: true,
        channel,
        kind: "request",
        ...(options.authToken ? { authToken: options.authToken } : {}),
        payload: rpcReq,
      } satisfies PostMessageEnvelope)
      port.postMessage(prepared.value, prepared.transfer)
    })
  }

  return {
    request,
    async invoke<TResult = unknown>(method: OfficeAgentRpcMethod | string, params?: unknown): Promise<TResult> {
      const response = await request<TResult>(method, params)
      if ("error" in response) {
        const mapped = rpcCodeToOfficeErrorCode(response.error.code) ?? "TOOL_FAILED"
        throw new OfficeAgentError(mapped, response.error.message, {
          rpcCode: response.error.code,
          data: response.error.data,
        })
      }
      return response.result
    },
    dispose() {
      if (disposed) return
      disposed = true
      port.removeEventListener("message", onMessage)
      for (const [id, entry] of pending) {
        if (entry.timer !== undefined) clearTimeout(entry.timer)
        entry.resolve(
          createJsonRpcError(id, OFFICE_AGENT_RPC_ERROR_CODES.ABORTED, "MessagePort client was disposed."),
        )
      }
      pending.clear()
    },
  }
}
